using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using MiniSoftware;

namespace MiniExcelLib.OpenXml.Tests.Templates;

public class MiniWordBlankTemplateTests
{
    [Fact]
    public void ZeroByteTemplateProducesABlankDocument()
    {
        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, Array.Empty<byte>(), new { Name = "Ada" });

        AssertBlankDocument(output);
    }

    [Fact]
    public async Task EmptyPackageProducesABlankDocument()
    {
        using var template = new MemoryStream();
        WordprocessingDocument.Create(template, WordprocessingDocumentType.Document).Dispose();

        using var output = new MemoryStream();
        await MiniWord.SaveAsByTemplateAsync(output, template.ToArray(), new { });

        AssertBlankDocument(output);
    }

    [Fact]
    public void DocumentWithoutBodyKeepsItsHeader()
    {
        using var template = new MemoryStream();
        using (var word = WordprocessingDocument.Create(template, WordprocessingDocumentType.Document))
        {
            var main = word.AddMainDocumentPart();
            main.Document = new Document();
            var header = main.AddNewPart<HeaderPart>();
            header.Header = new Header(new Paragraph(new Run(new Text("{{Name}}"))));
        }

        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template.ToArray(), new { Name = "Ada" });

        output.Position = 0;
        using var result = WordprocessingDocument.Open(output, false);
        Assert.NotNull(result.MainDocumentPart!.Document.Body);
        Assert.Equal("Ada", Assert.Single(result.MainDocumentPart.HeaderParts).Header.InnerText);
    }

    [Fact]
    public void NonEmptyArchiveWithoutAMainPartIsRejected()
    {
        using var template = new MemoryStream();
        using (var zip = new ZipArchive(template, ZipArchiveMode.Create, leaveOpen: true))
            zip.CreateEntry("other.txt");

        using var output = new MemoryStream();
        Assert.Throws<OpenXmlPackageException>(() => MiniWord.SaveAsByTemplate(output, template.ToArray(), new { }));
        Assert.Equal(0, output.Length);
    }

    private static void AssertBlankDocument(Stream output)
    {
        output.Position = 0;
        using var word = WordprocessingDocument.Open(output, false);
        Assert.Empty(new OpenXmlValidator().Validate(word));
        Assert.Equal(string.Empty, word.MainDocumentPart!.Document.Body!.InnerText);
    }
}
