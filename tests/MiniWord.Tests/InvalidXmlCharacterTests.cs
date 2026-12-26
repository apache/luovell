using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using MiniSoftware;
using Xunit;

namespace MiniWordLib.Tests;

public class InvalidXmlCharacterTests
{
    [Theory]
    [InlineData("test\u0006test", "testtest")]
    [InlineData("\0a\u000Bb\u001F", "ab")]
    [InlineData("a\uFFFEb\uFFFF", "ab")]
    [InlineData("emoji \U0001F600 is kept", "emoji \U0001F600 is kept")]
    [InlineData("tab\tand <text> & \"quotes\" are kept", "tab\tand <text> & \"quotes\" are kept")]
    public void RemovesCharactersThatXmlDoesNotAllow(string value, string expected)
    {
        var body = Render("{{Value}}", new Dictionary<string, object> { ["Value"] = value });

        Assert.Equal(expected, body);
    }

    [Fact]
    public void RemovesLoneSurrogates()
    {
        // not a theory, because attributes cannot store lone surrogates
        const string value = "lone \uD83D surrogates \uDE00\uD83D";

        Assert.Equal("lone  surrogates ", Render("{{Value}}", new Dictionary<string, object> { ["Value"] = value }));
    }

    [Fact]
    public void RemovesThemFromAllKindsOfText()
    {
        const string value = "a\u0006b";

        Assert.Equal("abab", Render("{{Value}}", new Dictionary<string, object> { ["Value"] = new[] { value, value } }));
        Assert.Equal("ab", Render("{{Value}}", new Dictionary<string, object> { ["Value"] = new MiniWordColorText { Text = value } }));
        Assert.Equal("ab", Render("{{Value}}", new Dictionary<string, object> { ["Value"] = new MiniWordHyperLink { Url = "https://example.com", Text = value } }));
        Assert.Equal("ab", Render("{{Item.Name}}", new Dictionary<string, object> { ["Item"] = new Dictionary<string, object> { ["Name"] = value } }));
    }

    [Fact]
    public void RemovesThemFromHeadersAndFooters()
    {
        using var template = new MemoryStream();
        using (var document = WordprocessingDocument.Create(template, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new Document(new Body(NewParagraph("body")));
            main.AddNewPart<HeaderPart>().Header = new Header(NewParagraph("{{Value}}"));
            main.AddNewPart<FooterPart>().Footer = new Footer(NewParagraph("{{Value}}"));
        }

        using var output = new MemoryStream();
        output.SaveAsByTemplate(template.ToArray(), new Dictionary<string, object> { ["Value"] = "a\u0006b" });

        using var result = WordprocessingDocument.Open(output, false);
        Assert.Equal("ab", result.MainDocumentPart!.HeaderParts.Single().Header!.InnerText);
        Assert.Equal("ab", result.MainDocumentPart.FooterParts.Single().Footer!.InnerText);
    }

    private static string Render(string text, Dictionary<string, object> value)
    {
        using var template = new MemoryStream();
        using (var document = WordprocessingDocument.Create(template, WordprocessingDocumentType.Document))
        {
            document.AddMainDocumentPart().Document = new Document(new Body(NewParagraph(text)));
        }

        using var output = new MemoryStream();
        output.SaveAsByTemplate(template.ToArray(), value);

        using var result = WordprocessingDocument.Open(output, false);
        return result.MainDocumentPart!.Document!.Body!.InnerText;
    }

    private static Paragraph NewParagraph(string text) => new(new Run(new Text(text) { Space = SpaceProcessingModeValues.Preserve }));
}
