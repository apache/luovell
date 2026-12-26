using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using MiniSoftware;

namespace MiniExcelLib.OpenXml.Tests.Templates;

public class MiniWordIssue1433Tests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RepeatedRowsStayAtTemplatePosition(bool inContentControl)
    {
        using var template = new MemoryStream();
        using (var document = WordprocessingDocument.Create(template, WordprocessingDocumentType.Document))
        {
            var row = Row("{{Items.Name}}");
            OpenXmlElement target = inContentControl ? new SdtRow(new SdtContentRow(row)) : row;
            var table = new Table(Row("Before"), target, Row("After"));
            document.AddMainDocumentPart().Document = new Document(new Body(table));
        }

        using var output = new MemoryStream();
        var data = new { Items = new[] { new { Name = "One" }, new { Name = "Two" } } };
        MiniWord.SaveAsByTemplate(output, template.ToArray(), data);

        output.Position = 0;
        using var result = WordprocessingDocument.Open(output, false);
        var rows = result.MainDocumentPart!.Document.Descendants<TableRow>().ToArray();
        Assert.Equal(new[] { "Before", "One", "Two", "After" }, rows.Select(row => row.InnerText));
        if (inContentControl)
        {
            Assert.IsType<SdtContentRow>(rows[1].Parent);
            Assert.Same(rows[1].Parent, rows[2].Parent);
        }
    }

    private static TableRow Row(string value) => new(new TableCell(new Paragraph(new Run(new Text(value)))));
}
