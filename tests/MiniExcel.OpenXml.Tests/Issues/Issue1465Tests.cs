using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using MiniSoftware;
using MiniSoftware.Utility;

namespace MiniExcelLib.OpenXml.Tests.Issues;

// https://github.com/apache/luovell/issues/1465
public class Issue1465Tests
{
    [Fact]
    public void InlineHyperlink_PreservesSurroundingTextAndFormatting()
    {
        var template = CreateTemplate(new Run(new RunProperties(new Bold()),
            new Text("See {{Link}} for {{Topic}}.")));
        var link = new MiniWordHyperLink
        {
            Text = "API & docs",
            Url = "https://example.org/docs?a=1&b=2",
            TargetFrame = TargetFrameType.Self,
            UnderLineValue = UnderlineValues.Double
        };
        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template, new { Link = link, Topic = "details" });

        output.Position = 0;
        using var document = WordprocessingDocument.Open(output, false);
        var part = document.MainDocumentPart!;
        var paragraph = Assert.Single(part.Document.Body!.Elements<Paragraph>());
        var hyperlink = Assert.Single(paragraph.Elements<Hyperlink>());
        Assert.Equal("See API & docs for details.", paragraph.InnerText);
        Assert.Equal("_self", hyperlink.TargetFrame!.Value);
        var run = Assert.Single(hyperlink.Elements<Run>());
        Assert.Equal(link.Text, Assert.Single(run.Elements<Text>()).Text);
        Assert.Equal("Hyperlink", run.RunProperties!.RunStyle!.Val!.Value);
        Assert.Equal(UnderlineValues.Double, run.RunProperties.Underline!.Val!.Value);
        Assert.All(paragraph.Elements<Run>(), r => Assert.NotNull(r.RunProperties?.Bold));
        var relationship = Assert.Single(part.HyperlinkRelationships);
        Assert.Equal(relationship.Id, hyperlink.Id!.Value);
        Assert.True(relationship.IsExternal);
        Assert.Equal(new Uri(link.Url), relationship.Uri);
        Assert.Empty(new OpenXmlValidator().Validate(document).Select(e => e.Description));
    }

    [Fact]
    public async Task HyperlinkCollection_WritesLinksInOrderWithSeparateBreaks()
    {
        var template = CreateTemplate(new Run(new Text("Before"), new Text("{{Links}}"), new Text("After")));
        var links = new[]
        {
            new MiniWordHyperLink { Text = "First", Url = "https://example.org/first" },
            new MiniWordHyperLink { Text = "Second", Url = "https://example.org/second" }
        };
        using var output = new MemoryStream();
        await MiniWord.SaveAsByTemplateAsync(output, template, new Dictionary<string, object> { ["Links"] = links });

        output.Position = 0;
        using var document = WordprocessingDocument.Open(output, false);
        var part = document.MainDocumentPart!;
        var paragraph = Assert.Single(part.Document.Body!.Elements<Paragraph>());
        var hyperlinks = paragraph.Elements<Hyperlink>().ToArray();
        Assert.Equal(links.Select(l => l.Text), hyperlinks.Select(h => h.InnerText));
        Assert.Equal("BeforeFirstSecondAfter", paragraph.InnerText);
        Assert.IsType<Break>(Assert.Single(hyperlinks[0].NextSibling<Run>()!.ChildElements));
        Assert.Equal(links.Select(l => new Uri(l.Url)),
            hyperlinks.Select(h => part.HyperlinkRelationships.Single(r => r.Id == h.Id!.Value).Uri));
        Assert.Empty(new OpenXmlValidator().Validate(document).Select(e => e.Description));
    }

    private static byte[] CreateTemplate(Run run)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            document.AddMainDocumentPart().Document = new Document(new Body(new Paragraph(run)));
        }
        return stream.ToArray();
    }
}
