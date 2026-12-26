using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using MiniSoftware;

namespace MiniExcelLib.OpenXml.Tests.Templates;

public class MiniWordForeachFormattingTests
{
    [Fact]
    public void ForeachInTablePreservesFormattingOfEachField()
    {
        var paragraph = new Paragraph(
            new Run(new Text("{{foreach{{Rows.Details.Index}}. ")),
            new Run(new RunProperties(new Underline { Val = UnderlineValues.Single }), new Text("{{Rows.Details.Name}}")),
            new Run(new Text(" (")),
            new Run(new RunProperties(new Bold()), new Text("{{Rows.Details.City}}")),
            new Run(new Text(")endforeach}}")));
        var table = new Table(new TableRow(new TableCell(new Paragraph(new Run(new Text("{{Rows.Label}}")))),
            new TableCell(paragraph)));
        var details = new List<MiniWordForeach>
        {
            new() { Value = new() { ["Index"] = 1, ["Name"] = "Ada", ["City"] = "London" }, Separator = ", " },
            new() { Value = new() { ["Index"] = 2, ["Name"] = "Lin", ["City"] = "Paris" } }
        };
        var data = new { Rows = new[] { new { Label = "Guests", Details = details } } };

        var result = Render(new Body(table), data);

        var cell = result.Descendants<TableCell>().Last();
        Assert.Equal("1. Ada (London), 2. Lin (Paris)", cell.InnerText);
        var runs = cell.Descendants<Run>().Where(r => r.InnerText.Length > 0).ToArray();
        var underlined = runs.Where(r => r.RunProperties?.Underline?.Val?.Value == UnderlineValues.Single);
        var bold = runs.Where(r => r.RunProperties?.Bold != null);
        Assert.Equal(["Ada", "Lin"], underlined.Select(r => r.InnerText));
        Assert.Equal(["London", "Paris"], bold.Select(r => r.InnerText));
    }

    [Fact]
    public void ForeachWithSplitTagsUnderlinesOnlyTheValues()
    {
        var paragraph = new Paragraph(
            new Run(new Text("Names: {{fore")),
            new Run(new Text("ach{{")),
            new Run(new RunProperties(new Underline { Val = UnderlineValues.Single }), new Text("Items.Na")),
            new Run(new Text("me}}endforeach}}.")));
        var data = new Dictionary<string, object>
        {
            ["Items"] = new List<MiniWordForeach>
            {
                new() { Value = new() { ["Name"] = "Ada" }, Separator = " / " },
                new() { Value = new() { ["Name"] = "Lin" } }
            }
        };

        var result = Render(new Body(paragraph), data);

        Assert.Equal("Names: Ada / Lin.", result.InnerText);
        var underlined = result.Descendants<Run>().Where(r => r.RunProperties?.Underline != null);
        Assert.Equal(["Ada", "Lin"], underlined.Select(r => r.InnerText));
    }

    [Fact]
    public void ForeachKeepsTheSeparatorBetweenVisibleItemsPlain()
    {
        var paragraph = new Paragraph(
            new Run(new Text("{{foreach{{if({{Items.Show}},==,1)if")),
            new Run(new RunProperties(new Italic()), new Text("{{Items.Name}}")),
            new Run(new Text("endif}}endforeach}}")));
        var data = new Dictionary<string, object>
        {
            ["Items"] = new List<MiniWordForeach>
            {
                new() { Value = new() { ["Show"] = 1, ["Name"] = "Ada" }, Separator = " / " },
                new() { Value = new() { ["Show"] = 0, ["Name"] = "Sam" }, Separator = " | " },
                new() { Value = new() { ["Show"] = 1, ["Name"] = "Lin" } }
            }
        };

        var result = Render(new Body(paragraph), data);

        Assert.Equal("Ada / Lin", result.InnerText);
        var italic = result.Descendants<Run>().Where(r => r.RunProperties?.Italic != null);
        Assert.Equal(["Ada", "Lin"], italic.Select(r => r.InnerText));
    }

    private static Body Render(Body body, object data)
    {
        using var template = new MemoryStream();
        using (var document = WordprocessingDocument.Create(template, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            document.AddMainDocumentPart().Document = new Document(body);
        }

        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template.ToArray(), data);
        output.Position = 0;
        using var rendered = WordprocessingDocument.Open(output, false);
        return rendered.MainDocumentPart!.Document.Body!;
    }
}
