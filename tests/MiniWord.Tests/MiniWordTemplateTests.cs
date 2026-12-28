using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Apache.Luovell;
using MiniWordEngine = Apache.Luovell.MiniWord;
using Apache.Luovell.Common.Enums;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace MiniWord.Tests;

public sealed class MiniWordTemplateTests
{
    [Fact]
    public void AssemblyDoesNotReferenceOpenXmlSdk()
    {
        var references = typeof(MiniWordPicture).Assembly.GetReferencedAssemblies();

        Assert.DoesNotContain(
            references,
            reference => reference.Name?.StartsWith(
                "DocumentFormat.OpenXml",
                StringComparison.Ordinal) == true);
    }
    [Fact]
    public void SaveAsByTemplateCreatesValidDocument()
    {
        using var directory = TemporaryDirectory.Create();
        var templatePath = directory.GetPath("template.docx");
        var outputPath = directory.GetPath("output.docx");

        CreateTemplate(templatePath);
        MiniWordEngine.SaveAsByTemplate(
            outputPath,
            templatePath,
            CreateValues());

        AssertGeneratedDocument(outputPath);
    }

    [Fact]
    public async Task SaveAsByTemplateAsyncCreatesValidDocument()
    {
        using var directory = TemporaryDirectory.Create();
        var templatePath = directory.GetPath("template.docx");
        var outputPath = directory.GetPath("output.docx");

        CreateTemplate(templatePath);
        await using (var stream = File.Create(outputPath))
        {
            await stream.SaveAsByTemplateAsync(
                await File.ReadAllBytesAsync(templatePath),
                CreateValues());
        }

        AssertGeneratedDocument(outputPath);
    }

    private static object CreateValues()
    {
        return new
        {
            Name = "Ada",
            Link = new MiniWordHyperLink
            {
                Url = "https://example.com/target",
                Text = "Open XML SDK",
                UnderLineValue = UnderlineValues.Double
            },
            InlinePicture = new MiniWordPicture(
                PngBytes(),
                Extension.Png,
                96,
                48),
            AnchorPicture = new MiniWordPicture(
                PngBytes(),
                Extension.Png,
                64,
                32)
            {
                WrappingType = MiniWordPictureWrappingType.Anchor,
                HorizontalPositionOffset = 12,
                VerticalPositionOffset = 8,
                BehindDoc = true,
                AllowOverlap = true
            },
            Colored = new[]
            {
                new MiniWordColorText
                {
                    Text = "red",
                    FontColor = "#ff0000",
                    HighlightColor = "#ffff00"
                },
                new MiniWordColorText
                {
                    Text = " blue",
                    FontColor = "#0000ff"
                }
            },
            Lines = new[] { "first", "second" },
            Items = new[]
            {
                new { Value = "one" },
                new { Value = "two" }
            },
            IsVisible = true
        };
    }

    private static void CreateTemplate(string path)
    {
        using var stream = File.Create(path);
        using var document = WordprocessingDocument.Create(
            stream,
            WordprocessingDocumentType.Document,
            true);
        var mainPart = document.AddMainDocumentPart();
        var headerPart = mainPart.AddNewPart<HeaderPart>();
        headerPart.Header = new W.Header(
            new W.Paragraph(
                new W.Run(
                    new W.Text("Header "),
                    new W.Text("{{Name}}"))));

        var footerPart = mainPart.AddNewPart<FooterPart>();
        footerPart.Footer = new W.Footer(
            new W.Paragraph(
                new W.Run(
                    new W.Text("Footer "),
                    new W.Text("{{Name}}"))));

        mainPart.Document = new W.Document(
            new W.Body(
                SplitTagParagraph("Hello ", "Name"),
                PlaceholderParagraph("Link"),
                PlaceholderParagraph("InlinePicture"),
                PlaceholderParagraph("AnchorPicture"),
                PlaceholderParagraph("Colored"),
                PlaceholderParagraph("Lines"),
                RepeatingTable(),
                MarkerParagraph("@foreach {{Items}}"),
                PlaceholderParagraph("Items.Value"),
                MarkerParagraph("@endforeach"),
                MarkerParagraph("@if IsVisible == true"),
                MarkerParagraph("condition visible"),
                MarkerParagraph("@endif"),
                MarkerParagraph("@if IsVisible == false"),
                MarkerParagraph("condition hidden"),
                MarkerParagraph("@endif"),
                new W.SectionProperties(
                    new W.HeaderReference
                    {
                        Id = mainPart.GetIdOfPart(headerPart),
                        Type = W.HeaderFooterValues.Default
                    },
                    new W.FooterReference
                    {
                        Id = mainPart.GetIdOfPart(footerPart),
                        Type = W.HeaderFooterValues.Default
                    },
                    new W.PageSize
                    {
                        Width = 11906,
                        Height = 16838
                    },
                    new W.PageMargin
                    {
                        Top = 1440,
                        Right = 1440,
                        Bottom = 1440,
                        Left = 1440,
                        Header = 720,
                        Footer = 720,
                        Gutter = 0
                    })));
    }

    private static W.Paragraph SplitTagParagraph(string prefix, string key)
    {
        return new W.Paragraph(
            new W.Run(new W.Text(prefix + "{{")),
            new W.Run(new W.Text(key + "}}")));
    }

    private static W.Paragraph PlaceholderParagraph(string key)
    {
        return new W.Paragraph(
            new W.Run(new W.Text("{{" + key + "}}")));
    }

    private static W.Paragraph MarkerParagraph(string text)
    {
        return new W.Paragraph(new W.Run(new W.Text(text)));
    }

    private static W.Table RepeatingTable()
    {
        return new W.Table(
            new W.TableProperties(),
            new W.TableGrid(new W.GridColumn { Width = "4000" }),
            new W.TableRow(
                new W.TableCell(
                    new W.Paragraph(
                        new W.Run(new W.Text("{{Items.Value}}"))))));
    }

    private static byte[] PngBytes()
    {
        return Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
    }

    private static void AssertGeneratedDocument(string path)
    {
        using var document = WordprocessingDocument.Open(path, false);
        AssertSchemaValid(document);

        var bodyText = document.MainDocumentPart?.Document.Body?.InnerText ?? string.Empty;
        var headerText = string.Concat(
            document.MainDocumentPart?.HeaderParts.Select(
                part => part.Header.InnerText) ??
            Enumerable.Empty<string>());
        var footerText = string.Concat(
            document.MainDocumentPart?.FooterParts.Select(
                part => part.Footer.InnerText) ??
            Enumerable.Empty<string>());

        Assert.Contains("Hello Ada", bodyText);
        Assert.Contains("one", bodyText);
        Assert.Contains("two", bodyText);
        Assert.Contains("condition visible", bodyText);
        Assert.DoesNotContain("condition hidden", bodyText);
        Assert.DoesNotContain("{{", bodyText);
        Assert.Contains("Ada", headerText);
        Assert.Contains("Ada", footerText);

        Assert.Single(document.MainDocumentPart!.HyperlinkRelationships);
        Assert.Equal(2, document.MainDocumentPart.ImageParts.Count());
        Assert.Single(
            document.MainDocumentPart.Document.Descendants<
                DocumentFormat.OpenXml.Drawing.Wordprocessing.Inline>());
        Assert.Single(
            document.MainDocumentPart.Document.Descendants<
                DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor>());
    }

    private static void AssertSchemaValid(WordprocessingDocument document)
    {
        foreach (var version in new[]
                 {
                     FileFormatVersions.Office2007,
                     FileFormatVersions.Office2010,
                     FileFormatVersions.Office2013
                 })
        {
            var validator = new OpenXmlValidator(version);
            var errors = validator.Validate(document).ToArray();

            Assert.True(
                errors.Length == 0,
                $"{version} validation failed:{Environment.NewLine}{FormatErrors(errors)}");
        }
    }
    private static string FormatErrors(IEnumerable<ValidationErrorInfo> errors)
    {
        return string.Join(
            Environment.NewLine,
            errors.Select(error =>
                $"{error.ErrorType}: {error.Description} " +
                $"[{error.Part?.Uri} / {error.Path?.XPath}]"));
    }
}

internal sealed class TemporaryDirectory : IDisposable
{
    private TemporaryDirectory(string path)
    {
        Path = path;
    }

    internal static TemporaryDirectory Create()
    {
        var path = System.IO.Path.Combine(
            System.IO.Path.GetTempPath(),
            "miniword-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(path);
        return new TemporaryDirectory(path);
    }

    internal string Path { get; }

    internal string GetPath(string fileName)
    {
        return System.IO.Path.Combine(Path, fileName);
    }

    public void Dispose()
    {
        if (Directory.Exists(Path))
        {
            Directory.Delete(Path, true);
        }
    }
}
