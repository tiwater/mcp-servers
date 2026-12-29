using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace Dockit.Docx.Tests;

public sealed class TableRunStyleTests
{
    [Fact]
    public void TableReadRetainsDistinctStylesOnAdjacentIdenticalCharacters()
    {
        var file = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid():N}.docx");
        try
        {
            using (var doc = WordprocessingDocument.Create(file, WordprocessingDocumentType.Document))
            {
                var paragraph = new Paragraph(
                    new Run(new Text("Q")),
                    new Run(new RunProperties(new Color { Val = "FF0000" },
                        new Underline { Val = UnderlineValues.Single }), new Text("Q")),
                    new Run(new RunProperties(new Color { Val = "000000" },
                        new Underline { Val = UnderlineValues.None }), new Text("X")));
                doc.AddMainDocumentPart().Document = new Document(new Body(
                    new Table(new TableGrid(new GridColumn()), new TableRow(new TableCell(paragraph)))));
            }
            var table = Assert.Single(Observation.ReadAllTables(file).Tables);
            var nodes = table.Rows[0].Cells[0].Paragraphs[0].TextNodes;
            Assert.Collection(nodes,
                plain => { Assert.Null(plain.Color); Assert.Null(plain.Underline); },
                marked => { Assert.Equal("FF0000", marked.Color); Assert.Equal("single", marked.Underline); },
                ordinary => { Assert.Equal("000000", ordinary.Color); Assert.Equal("none", ordinary.Underline); });
            Assert.NotEqual(nodes[0].Address, nodes[1].Address);
        }
        finally { File.Delete(file); }
    }
}
