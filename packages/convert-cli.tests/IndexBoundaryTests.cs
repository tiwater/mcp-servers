using System.IO.Compression;
using System.Xml.Linq;
using Dockit.Convert;
using Xunit;

namespace Dockit.Convert.Tests;

public class IndexBoundaryTests
{
    [Theory]
    [InlineData("same paragraph")]
    [InlineData("with punctuation · ")]
    public void SharedParagraphRetainsBothIndexesAndSeparator(string separator)
    {
        var dir = Directory.CreateTempSubdirectory();
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        string Create(string label)
        {
            var path = Path.Combine(dir.FullName, label + ".docx");
            using var archive = ZipFile.Open(path, ZipArchiveMode.Create);
            using var content = archive.CreateEntry("word/document.xml").Open();
            XElement Run(string tag, object value) => new(w + "r", new XElement(w + tag, value));
            XElement Field(string kind) => Run("fldChar", new XAttribute(w + "fldCharType", kind));
            object[] Index(string name) => [Field("begin"), Run("instrText", $"TOC \\c \"{name}\""), Field("separate"), Run("t", label + name)];
            new XElement(w + "document", new XElement(w + "body",
                new XElement(w + "p", Index("Figures")),
                new XElement(w + "p", Field("end"), Run("t", separator), Index("Tables")),
                new XElement(w + "p", Field("end")))).Save(content);
            return path;
        }
        try
        {
            var output = Path.Combine(dir.FullName, "result.docx");
            DocxFieldResultMerger.Merge(Create("old"), Create("new"), output);
            using var zip = ZipFile.OpenRead(output);
            using var stream = zip.GetEntry("word/document.xml")!.Open();
            var doc = XDocument.Load(stream);
            Assert.Equal(new[] { "newFigures", separator, "newTables" }, doc.Descendants(w + "t").Select(t => t.Value));
        }
        finally { dir.Delete(true); }
    }
}
