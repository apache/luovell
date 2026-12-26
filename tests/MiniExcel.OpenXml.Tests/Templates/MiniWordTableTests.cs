using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using MiniSoftware;

namespace MiniExcelLib.OpenXml.Tests.Templates;

public class MiniWordTableTests
{
    [Fact]
    public void EachListSuppliesItsOwnFieldsUntilTheLongestListEnds()
    {
        var data = new
        {
            Authors = new[] { new { Name = "Ada", Id = 1 } },
            Editors = new[] { new { Name = "Eve" }, new { Name = "Eli" }, new { Name = "Ed" } },
            Reviewers = new[] { new { Name = "Sam" }, new { Name = "Jo" } }
        };

        var rows = Render(data, "{{Authors.Name}}", "{{Editors.Name}}", "{{Authors.Id}}", "{{Reviewers.Name}}");

        Assert.Equal(3, rows.Length);
        Assert.Equal(new[] { "Ada", "Eve", "1", "Sam" }, rows[0]);
        Assert.Equal(new[] { "", "Eli", "", "Jo" }, rows[1]);
        Assert.Equal(new[] { "", "Ed", "", "" }, rows[2]);
    }

    [Fact]
    public void EqualLengthListsPairItemsByPosition()
    {
        var data = new Dictionary<string, object>
        {
            ["Left"] = Enumerable.Range(1, 2).Select(id => new { Id = id }),
            ["Right"] = new[] { new { Id = 20 }, new { Id = 10 } }
        };

        var rows = Render(data, "{{Left.Id}}", "{{Right.Id}}");

        Assert.Equal(2, rows.Length);
        Assert.Equal(new[] { "1", "20" }, rows[0]);
        Assert.Equal(new[] { "2", "10" }, rows[1]);
    }

    [Fact]
    public void TwoListsCanShareACellAndUseNestedPaths()
    {
        var data = new Dictionary<string, object>
        {
            ["Team"] = new { Leads = new[] { new { Name = "Ada" }, new { Name = "Sam" } } },
            ["Editors"] = new[] { new Dictionary<string, object> { ["Name"] = "Eve" } }
        };

        var rows = Render(data, "{{Team.Leads.Name}} / {{Editors.Name}}", "{{Team.Leads.Name}}");

        Assert.Equal(2, rows.Length);
        Assert.Equal(new[] { "Ada / Eve", "Ada" }, rows[0]);
        Assert.Equal(new[] { "Sam / ", "Sam" }, rows[1]);
    }

    [Fact]
    public void EmptyFirstListLeavesOtherListsAndSharedValuesInPlace()
    {
        var data = new
        {
            Title = "Report",
            Team = new { Name = "West" },
            Authors = Array.Empty<object>(),
            Editors = new[] { new { Name = "Eve" }, new { Name = "Eli" } }
        };

        var rows = Render(data, "{{Title}}", "{{Team.Name}}", "{{Authors.Name}}", "{{Editors.Name}}");

        Assert.Equal(2, rows.Length);
        Assert.Equal(new[] { "Report", "West", "", "Eve" }, rows[0]);
        Assert.Equal(new[] { "Report", "West", "", "Eli" }, rows[1]);
    }

    [Fact]
    public void EmptyListsRemoveOnlyTheTemplateRow()
    {
        var data = new { Authors = Array.Empty<object>(), Editors = Array.Empty<object>() };

        Assert.Empty(Render(data, "{{Authors.Name}}", "{{Editors.Name}}"));
        Assert.Empty(Render(data, "{{Authors.Name}}"));
    }

    [Fact]
    public void SingleListKeepsFieldsTogetherInTemplateOrder()
    {
        var data = new { Items = new[] { new { Id = 1, Name = "Pen" }, new { Id = 2, Name = "Book" } } };

        var rows = Render(data, "{{Items.Name}}", "#{{Items.Id}}");

        Assert.Equal(2, rows.Length);
        Assert.Equal(new[] { "Pen", "#1" }, rows[0]);
        Assert.Equal(new[] { "Book", "#2" }, rows[1]);
    }

    private static string[][] Render(object data, params string[] cells)
    {
        static TableRow Row(params string[] values) =>
            new(values.Select(value => new TableCell(new Paragraph(new Run(new Text(value))))));

        using var template = new MemoryStream();
        using (var document = WordprocessingDocument.Create(template, WordprocessingDocumentType.Document))
        {
            var table = new Table(Row("Header"), Row(cells), Row("Footer"));
            document.AddMainDocumentPart().Document = new Document(new Body(table));
        }

        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template.ToArray(), data);
        output.Position = 0;
        using var result = WordprocessingDocument.Open(output, false);
        var rows = result.MainDocumentPart!.Document.Descendants<TableRow>().ToArray();
        Assert.Equal("Header", rows.First().InnerText);
        Assert.Equal("Footer", rows.Last().InnerText);
        return rows[1..^1].Select(row => row.Elements<TableCell>().Select(cell => cell.InnerText).ToArray()).ToArray();
    }
}
