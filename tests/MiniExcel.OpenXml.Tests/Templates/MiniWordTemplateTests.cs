using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using MiniSoftware;

namespace MiniExcelLib.OpenXml.Tests.Templates;

public class MiniWordTemplateTests
{
    [Theory]
    [InlineData("From {{na", "me}}")]
    [InlineData("From {", "{name}}")]
    public void SaveAsByTemplate_ReplacesSplitPlaceholderAfterText(string firstRun, string secondRun)
    {
        var paragraph = Render(new { name = "Ada" }, firstRun, secondRun);

        Assert.Equal("From Ada", paragraph.InnerText);
    }

    [Fact]
    public void SaveAsByTemplate_ReplacesSplitPlaceholderAfterCompletePlaceholder()
    {
        var paragraph = Render(new { first = "Ada", second = "Bob" }, "{{first}} to {{sec", "ond}}");

        Assert.Equal("Ada to Bob", paragraph.InnerText);
    }

    [Fact]
    public void SaveAsByTemplate_PreservesSpacesAcrossRuns()
    {
        var paragraph = Render(new { start = "11-may-2025", end = "11-may-2026" },
            "From", "  {{sta", "rt}}  ", "to ", "{{end}}");

        Assert.Equal("From  11-may-2025  to 11-may-2026", paragraph.InnerText);
        var date = Assert.Single(paragraph.Descendants<Text>(), t => t.Text == "  11-may-2025  ");
        var separator = Assert.Single(paragraph.Descendants<Text>(), t => t.Text == "to ");
        Assert.Equal(SpaceProcessingModeValues.Preserve, date.Space?.Value);
        Assert.Equal(SpaceProcessingModeValues.Preserve, separator.Space?.Value);
    }

    [Fact]
    public void SaveAsByTemplate_PreservesSpacesBetweenPlaceholdersInTheirOwnRun()
    {
        var paragraph = Render(new { first = "A", second = "B" }, "{{first}}", "  ", "{{second}}");

        Assert.Equal("A  B", paragraph.InnerText);
        var spaces = Assert.Single(paragraph.Descendants<Text>(), t => t.Text == "  ");
        Assert.Equal(SpaceProcessingModeValues.Preserve, spaces.Space?.Value);
    }

    [Theory]
    [InlineData(" {{name}}", "Ada", " Ada")]
    [InlineData("{{name}} ", "Ada", "Ada ")]
    [InlineData("{{name}}", "  Ada  ", "  Ada  ")]
    public void SaveAsByTemplate_PreservesBoundarySpaces(string template, string name, string expected)
    {
        var paragraph = Render(new { name }, template);

        Assert.Equal(expected, paragraph.InnerText);
        var text = Assert.Single(paragraph.Descendants<Text>(), t => t.Text.Length > 0);
        Assert.Equal(SpaceProcessingModeValues.Preserve, text.Space?.Value);
    }

    [Fact]
    public void SaveAsByTemplate_LeavesAdjacentPlaceholdersWithoutSpaces()
    {
        var paragraph = Render(new { first = "A", second = "B" }, "{{first}}", "{{second}}");

        Assert.Equal("AB", paragraph.InnerText);
        Assert.All(paragraph.Descendants<Text>(), text => Assert.Null(text.Space));
    }

    private static Paragraph Render(object values, params string[] runs)
    {
        using var template = new MemoryStream();
        using (var document = WordprocessingDocument.Create(template, WordprocessingDocumentType.Document))
        {
            var paragraph = new Paragraph(runs.Select(text => new Run(new Text(text))));
            document.AddMainDocumentPart().Document = new Document(new Body(paragraph));
        }

        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template.ToArray(), values);
        output.Position = 0;
        using var result = WordprocessingDocument.Open(output, false);
        return result.MainDocumentPart!.Document.Body!.GetFirstChild<Paragraph>()!;
    }
}
