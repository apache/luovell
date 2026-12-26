using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using MiniSoftware;

namespace MiniExcelLib.OpenXml.Tests.Templates;

public class MiniWordLeadingSpaceTests
{
    [Theory]
    [InlineData("{{name}}", " hello", " hello")]
    [InlineData("  {{name}}", "hello", "  hello")]
    [InlineData("{{if(1,==,1)if  helloendif}}", "unused", "  hello")]
    [InlineData("{{name}}", "   ", "   ")]
    public void PreservesSpacesAtTheStartOfRenderedText(string placeholder, string name, string expected)
    {
        var paragraph = Render(placeholder, name);

        Assert.Equal(expected, paragraph.InnerText);
        var text = Assert.Single(paragraph.Descendants<Text>(), t => t.Text.Length > 0);
        Assert.Equal(SpaceProcessingModeValues.Preserve, text.Space?.Value);
    }

    [Fact]
    public void PreservesIndentedLinesInAList()
    {
        var paragraph = Render("{{name}}", new[] { "first", "  second" });

        Assert.Single(paragraph.Descendants<Break>());
        var first = Assert.Single(paragraph.Descendants<Text>(), t => t.Text == "first");
        var second = Assert.Single(paragraph.Descendants<Text>(), t => t.Text == "  second");
        Assert.Null(first.Space);
        Assert.Equal(SpaceProcessingModeValues.Preserve, second.Space?.Value);
    }

    private static Paragraph Render(string placeholder, object name)
    {
        using var template = new MemoryStream();
        using (var document = WordprocessingDocument.Create(template, WordprocessingDocumentType.Document))
        {
            var paragraph = new Paragraph(new Run(new Text(placeholder)));
            document.AddMainDocumentPart().Document = new Document(new Body(paragraph));
        }

        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template.ToArray(), new { name });
        output.Position = 0;
        using var result = WordprocessingDocument.Open(output, false);
        return Assert.Single(result.MainDocumentPart!.Document.Body!.Elements<Paragraph>());
    }
}
