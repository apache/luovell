using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using MiniExcelLib.Tests.Common.Utils;
using MiniSoftware;
using MiniSoftware.Common.Enums;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;

namespace MiniExcelLib.OpenXml.Tests.Templates;

public class MiniWordPictureTests
{
    private static readonly string PngPath = PathHelper.GetFile("xlsx/Issue327/TestIssue327.png");

    [Fact]
    public void OmittedDimensionsUseOriginalPixelsForPathsAndBytes()
    {
        AssertSize(Assert.Single(Render(new MiniWordPicture(PngPath))), 1920, 1032);
        var bytes = File.ReadAllBytes(PngPath);
        AssertSize(Assert.Single(Render(new MiniWordPicture(bytes, Extension.Png))), 1920, 1032);
    }

    [Fact]
    public void CollectionScalesEachPictureAndKeepsItsWrappingType()
    {
        var pictures = new[]
        {
            new MiniWordPicture(PngPath, width: 400),
            new MiniWordPicture(File.ReadAllBytes(PngPath), Extension.Png, height: 86)
            {
                WrappingType = MiniWordPictureWrappingType.Anchor
            }
        };

        var drawings = Render(pictures);

        Assert.Equal(2, drawings.Length);
        Assert.IsType<DW.Inline>(drawings[0].FirstChild);
        AssertSize(drawings[0], 400, 215);
        Assert.IsType<DW.Anchor>(drawings[1].FirstChild);
        AssertSize(drawings[1], 160, 86);
    }

    [Fact]
    public void ExplicitDimensionsOverrideTheAspectRatioIncludingTheOldDefaults()
    {
        AssertSize(Assert.Single(Render(new MiniWordPicture(PngPath, 400, 400))), 400, 400);
        var picture = new MiniWordPicture(File.ReadAllBytes(PngPath), Extension.Png, 123, 45);
        AssertSize(Assert.Single(Render(picture)), 123, 45);
    }

    [Fact]
    public void ScalingRoundsToDrawingUnitsInsteadOfWholePixels()
    {
        var drawing = Assert.Single(Render(new MiniWordPicture(PngPath, width: 1)));
        var frame = Assert.Single(drawing.Descendants<DW.Extent>());
        Assert.Equal(9525L, frame.Cx!.Value);
        Assert.Equal(5120L, frame.Cy!.Value); // 9525 * 1032 / 1920
    }

    [Fact]
    public void ReadsJpegWithoutAnAppMarker()
    {
        byte[] jpeg = [0xFF, 0xD8, 0xFF, 0xC0, 0, 11, 8, 0, 32, 0, 64, 1, 1, 0x11, 0];
        AssertSize(Assert.Single(Render(new MiniWordPicture(jpeg, Extension.Jpeg))), 64, 32);
    }

    [Fact]
    public void ReusingPictureHonorsNewDataAndPropertyValues()
    {
        var picture = new MiniWordPicture(File.ReadAllBytes(PngPath), Extension.Png) { Width = 80L };
        AssertSize(Assert.Single(Render(picture)), 80, 43);

        picture.Bytes = File.ReadAllBytes(PathHelper.GetFile("images/github_logo.png"));
        picture.Width = 50L;
        AssertSize(Assert.Single(Render(picture)), 50, 50);
    }

    [Fact]
    public void UnreadableDimensionsFallBackOnlyForMissingSides()
    {
        byte[] truncated = [137, 80, 78, 71, 13, 10, 26, 10];
        var pictures = new[]
        {
            new MiniWordPicture(truncated, Extension.Png),
            new MiniWordPicture(truncated, Extension.Png, width: 90),
            new MiniWordPicture(truncated, Extension.Png, height: 50),
            new MiniWordPicture(truncated, Extension.Png, 100, 60)
        };

        Assert.Collection(Render(pictures),
            drawing => AssertSize(drawing, 400, 400),
            drawing => AssertSize(drawing, 90, 400),
            drawing => AssertSize(drawing, 400, 50),
            drawing => AssertSize(drawing, 100, 60));
    }

    private static Drawing[] Render(object value)
    {
        using var template = new MemoryStream();
        using (var document = WordprocessingDocument.Create(template, WordprocessingDocumentType.Document))
        {
            var paragraph = new Paragraph(new Run(new Text("{{photo}}")));
            document.AddMainDocumentPart().Document = new Document(new Body(paragraph));
        }

        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template.ToArray(), new Dictionary<string, object> { ["photo"] = value });
        output.Position = 0;
        using var result = WordprocessingDocument.Open(output, false);
        return result.MainDocumentPart!.Document.Descendants<Drawing>().ToArray();
    }

    private static void AssertSize(Drawing drawing, long width, long height)
    {
        var frame = Assert.Single(drawing.Descendants<DW.Extent>());
        var shape = Assert.Single(drawing.Descendants<A.Extents>());
        Assert.Equal(width * 9525, frame.Cx!.Value);
        Assert.Equal(height * 9525, frame.Cy!.Value);
        Assert.Equal(frame.Cx.Value, shape.Cx!.Value);
        Assert.Equal(frame.Cy.Value, shape.Cy!.Value);
    }
}
