using Dockit.Docx;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace Dockit.Docx.Tests;

public class LayoutTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LayoutIsAddressedAndAtomic(bool reject)
    {
        var root = Directory.CreateTempSubdirectory();
        try
        {
            var file = Path.Combine(root.FullName, "input.docx");
            using (var doc = WordprocessingDocument.Create(file, WordprocessingDocumentType.Document))
                doc.AddMainDocumentPart().Document = new Document(new Body(new Table(
                    new TableProperties(), new TableGrid(new GridColumn()),
                    new TableRow(new TableRowProperties(new TableRowHeight { Val = 240 }),
                        new TableCell(new Paragraph(new Run(new Text("first"))), new Paragraph(new Run(new Text("second"))))))));
            const string row = "/w:document[1]/w:body[1]/w:tbl[1]/w:tr[1]";
            const string cell = row + "/w:tc[1]";
            DocxObjectAddress At(string path) => new("/word/document.xml", path);
            var request = new NativeLayoutMutation.Request(file, [
                new(At(row), AutoHeight:true, RepeatHeader:true),
                new(At(cell), BottomBorder:true),
                new(At(cell+"/w:p[1]"), Alignment:"left", Color:"001122", HorizontalInsetChars:-50),
                new(At(cell+"/w:p[2]"), Alignment: reject ? "invalid" : "center")
            ], file, file+".json");
            if (reject)
            {
                var bytes = File.ReadAllBytes(file);
                Assert.Throws<InvalidOperationException>(()=>NativeLayoutMutation.Apply(request));
                Assert.Equal(bytes, File.ReadAllBytes(file));
                Assert.False(File.Exists(file+".json"));
                return;
            }
            NativeLayoutMutation.Apply(request);
            using var saved = WordprocessingDocument.Open(file,false);
            var body = saved.MainDocumentPart!.Document.Body!;
            Assert.Empty(body.Descendants<TableRowHeight>());
            Assert.Single(body.Descendants<TableHeader>());
            Assert.Single(body.Descendants<BottomBorder>());
            Assert.Equal("firstsecond",body.InnerText);
            Assert.Equal("001122",Assert.Single(body.Descendants<Color>()).Val!.Value);
            Assert.Equal(-50,Assert.Single(body.Descendants<Indentation>()).RightChars!.Value);
            Assert.Equal(JustificationValues.Center,body.Descendants<Justification>().Last().Val!.Value);
        }
        finally { root.Delete(true); }
    }
}
