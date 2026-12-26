using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using MiniSoftware;

namespace MiniExcelLib.OpenXml.Tests.Templates;

public class MiniWordTableLineBreakTests
{
    [Theory]
    [InlineData("line1\r\nline2\r\nline3", "line1\nline2\nline3")]
    [InlineData("line1\nline2\nline3", "line1\nline2\nline3")]
    [InlineData("line1\rline2\rline3", "line1\nline2\nline3")]
    [InlineData("\r\nline1\n\nline2\r\n", "\nline1\n\nline2\n")]
    public void TableCellKeepsEachLineBreakInPlace(string value, string expected)
    {
        using var template = new MemoryStream();
        using (var document = WordprocessingDocument.Create(template, WordprocessingDocumentType.Document))
        {
            var run = new Run(new Text("{{Items.Description}}"), new Break(), new Text("footer"));
            var row = new TableRow(new TableCell(new Paragraph(run)));
            document.AddMainDocumentPart().Document = new Document(new Body(new Table(row)));
        }

        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template.ToArray(), new { Items = new[] { new { Description = value } } });

        output.Position = 0;
        using var result = WordprocessingDocument.Open(output, false);
        var cell = Assert.Single(result.MainDocumentPart!.Document!.Descendants<TableCell>());
        var paragraph = Assert.Single(cell.Elements<Paragraph>());
        var content = paragraph.Descendants<Run>().SelectMany(run => run.ChildElements);
        Assert.Equal(expected + "\nfooter", string.Concat(content.Select(node => node is Break ? "\n" : node.InnerText)));
        Assert.Equal(expected.Count(c => c == '\n') + 1, paragraph.Descendants<Break>().Count());
    }
}
