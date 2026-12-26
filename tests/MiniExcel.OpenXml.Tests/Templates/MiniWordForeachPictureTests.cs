using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing.Wordprocessing;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using MiniExcelLib.Tests.Common.Utils;
using MiniSoftware;
using MiniSoftware.Common.Enums;
using Blip = DocumentFormat.OpenXml.Drawing.Blip;

namespace MiniExcelLib.OpenXml.Tests.Templates;

public class MiniWordForeachPictureTests
{
    [Fact]
    public void NestedPicturesKeepTheirRowOrderAndSeparator()
    {
        var firstPath = PathHelper.GetFile("images/github_logo.png");
        var secondBytes = File.ReadAllBytes(PathHelper.GetFile("images/google_logo.png"));
        var first = new MiniWordPicture(firstPath, 180, 180);
        var second = new MiniWordPicture(secondBytes, Extension.Png) { WrappingType = MiniWordPictureWrappingType.Anchor };

        using var output = Render(
            Row("A", Item(first, "   "), Item(second)),
            Row("B", Item("before", ": "), Item(second, " / "), Item("after")));
        using var document = WordprocessingDocument.Open(output, false);
        var part = document.MainDocumentPart!;
        var rows = part.Document.Descendants<TableRow>().ToArray();
        Assert.Equal(2, rows.Length);
        Assert.Equal("A   ", string.Concat(rows[0].Descendants<Text>().Select(t => t.Text)));
        Assert.Equal("Bbefore:  / after", string.Concat(rows[1].Descendants<Text>().Select(t => t.Text)));
        var drawings = rows[0].Descendants<Drawing>().ToArray();
        Assert.Equal(2, drawings.Length);
        Assert.NotNull(drawings[0].GetFirstChild<Inline>());
        Assert.NotNull(drawings[1].GetFirstChild<Anchor>());
        var separator = Assert.IsType<Text>(drawings[0].NextSibling());
        Assert.Equal("   ", separator.Text);
        Assert.Equal(SpaceProcessingModeValues.Preserve, separator.Space!.Value);
        Assert.Same(drawings[1], separator.NextSibling());
        Assert.Equal(File.ReadAllBytes(firstPath), ImageBytes(part, drawings[0]));
        Assert.Equal(secondBytes, ImageBytes(part, drawings[1]));

        var mixed = Assert.Single(rows[1].Descendants<Drawing>());
        Assert.Equal(secondBytes, ImageBytes(part, mixed));
        Assert.Equal("before: ", Assert.IsType<Text>(mixed.PreviousSibling()).Text);
        Assert.Equal(" / after", Assert.IsType<Text>(mixed.NextSibling()).Text);
    }

    [Fact]
    public void NestedTextUsesThePreviousVisibleItemsSeparator()
    {
        using var output = Render(Row("A", Item("abc", ", "), Item(""), Item("def")));
        using var document = WordprocessingDocument.Open(output, false);
        var row = Assert.Single(document.MainDocumentPart!.Document.Descendants<TableRow>());
        Assert.Equal("abc, def", row.Elements<TableCell>().Last().InnerText);
        Assert.Empty(row.Descendants<Drawing>());
    }

    private static byte[] ImageBytes(MainDocumentPart part, Drawing drawing)
    {
        var id = Assert.Single(drawing.Descendants<Blip>()).Embed!.Value!;
        using var stream = Assert.IsType<ImagePart>(part.GetPartById(id)).GetStream();
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        return buffer.ToArray();
    }

    private static MiniWordForeach Item(object image, string separator = "|") => new()
    {
        Value = new Dictionary<string, object> { ["Image"] = image },
        Separator = separator
    };

    private static Dictionary<string, object> Row(string name, params MiniWordForeach[] items) => new()
    {
        ["Name"] = name,
        ["Images"] = items.ToList()
    };

    private static MemoryStream Render(params Dictionary<string, object>[] rows)
    {
        static TableCell Cell(string text) => new(new Paragraph(new Run(new Text(text))));

        using var template = new MemoryStream();
        using (var document = WordprocessingDocument.Create(template, WordprocessingDocumentType.Document))
        {
            var row = new TableRow(Cell("{{HPImages.Name}}"), Cell("{{foreach{{HPImages.Images.Image}}endforeach}}"));
            document.AddMainDocumentPart().Document = new Document(new Body(new Table(row)));
        }

        var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template.ToArray(), new Dictionary<string, object> { ["HPImages"] = rows });
        output.Position = 0;
        return output;
    }
}
