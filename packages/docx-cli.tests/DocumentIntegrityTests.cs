using System.IO.Packaging;
using Dockit.Docx;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace Dockit.Docx.Tests;

public class DocumentIntegrityTests
{
    [Theory]
    [InlineData("ins")]
    [InlineData("del")]
    [InlineData("moveFrom")]
    [InlineData("moveTo")]
    public void NormalizePreservesParagraphRevisionBeforeFormatting(string revision)
    {
        var dir = Directory.CreateTempSubdirectory();
        try
        {
            var path = Path.Combine(dir.FullName, "source.docx");
            var output = Path.Combine(dir.FullName, "output.docx");
            using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
            {
                var mark = new ParagraphMarkRunProperties($"""
                    <w:rPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                    <w:{revision} w:id="1" w:author="editor"/><w:b/></w:rPr>
                    """);
                doc.AddMainDocumentPart().Document = new Document(new Body(
                    new Paragraph(new ParagraphProperties(mark))));
            }
            DocxPackageNormalizer.Normalize(path, output);
            using var read = WordprocessingDocument.Open(output, false);
            var properties = read.MainDocumentPart!.Document.Descendants<ParagraphMarkRunProperties>().Single();
            Assert.Equal(new[] { revision, "b" }, properties.ChildElements.Select(e => e.LocalName));
        }
        finally { dir.Delete(true); }
    }

    [Fact]
    public void RowPaginationPreservesTrackedPropertiesAndOrder()
    {
        var row = new TableRow(new TableRowProperties(new TableRowHeight(), new TableRowPropertiesChange()));
        NativeTableBodyMutation.SetCantSplit(row, true);
        NativeTableBodyMutation.SetCantSplit(row, true);
        Assert.Single(row.TableRowProperties!.Elements<CantSplit>());
        Assert.IsType<TableRowPropertiesChange>(row.TableRowProperties.LastChild);
        NativeTableBodyMutation.SetCantSplit(row, false);
        Assert.Empty(row.TableRowProperties.Elements<CantSplit>());
        Assert.Single(row.TableRowProperties.Elements<TableRowHeight>());
    }

    [Theory]
    [InlineData("Embed", false, true)]
    [InlineData("Link", false, false)]
    [InlineData("Embed", true, false)]
    public void OnlyAnEmbeddedPreviewCanBeSkipped(string type, bool shared, bool readable)
    {
        const string rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var path = Path.GetTempFileName();
        try
        {
            using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
            {
                var part = doc.AddMainDocumentPart();
                var obj = part.AddEmbeddedObjectPart("application/vnd.openxmlformats-officedocument.oleObject", "obj");
                obj.FeedData(new MemoryStream([1, 2]));
                var extra = shared ? "<w:p><w:r><w:pict><v:shape><v:imagedata r:id='pic'/></v:shape></w:pict></w:r></w:p>" : "";
                part.Document = new Document($"""
                    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                      xmlns:r="{rel}" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:v="urn:schemas-microsoft-com:vml">
                      <w:body><w:p><w:r><w:object><v:shape id="s"><v:imagedata r:id="pic"/></v:shape>
                      <o:OLEObject Type="{type}" ShapeID="s" r:id="obj"/></w:object></w:r></w:p>{extra}</w:body>
                    </w:document>
                    """);
            }
            using (var package = Package.Open(path, FileMode.Open, FileAccess.ReadWrite))
                package.GetPart(new Uri("/word/document.xml", UriKind.Relative))
                    .CreateRelationship(new Uri("media/missing.png", UriKind.Relative), TargetMode.Internal, rel + "/image", "pic");
            var original = File.ReadAllBytes(path);
            if (readable)
            {
                using var doc = DocxSource.Open(path, out var missing);
                Assert.Equal(1, missing);
                Assert.Single(doc.MainDocumentPart!.EmbeddedObjectParts);
            }
            else Assert.Throws<InvalidDataException>(() => DocxSource.Open(path));
            Assert.Equal(original, File.ReadAllBytes(path));
        }
        finally { File.Delete(path); }
    }
}
