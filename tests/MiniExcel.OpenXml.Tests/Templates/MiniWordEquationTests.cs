using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using MiniSoftware;
using M = DocumentFormat.OpenXml.Math;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace MiniExcelLib.OpenXml.Tests.Templates;

public class MiniWordEquationTests
{
    [Fact]
    public void ReplacesInlineEquationAndOrdinaryTextInTheSameParagraph()
    {
        var paragraph = new W.Paragraph(
            new W.Run(new W.Text("Result {{Label}}")),
            new M.OfficeMath(new M.Run(new M.Text("{{X}}+{{X}}={{Point.Y}}"))));

        var result = Fill(paragraph, new { Label = "A", X = 3, Point = new { Y = 6 } });

        Assert.Equal("Result A", result.GetFirstChild<W.Run>()!.InnerText);
        Assert.Equal("3+3=6", result.GetFirstChild<M.OfficeMath>()!.InnerText);
    }

    [Fact]
    public void PreservesFractionAndRunFormattingWhenPlaceholderSpansRuns()
    {
        var fraction = new M.Fraction(
            new M.Numerator(
                new M.Run(new M.RunProperties(new M.NormalText()), new M.Text("x+{")),
                new M.Run(new M.Text("{Val")),
                new M.Run(new W.RunProperties(new W.Bold()), new M.Text("ue}}-y"))),
            new M.Denominator(new M.Run(new M.Text("{{Divisor}}"))));
        var paragraph = new W.Paragraph(new M.Paragraph(new M.OfficeMath(fraction)));

        var result = Fill(paragraph, new { Value = 42, Divisor = 2 });

        var output = Assert.Single(result.Descendants<M.Fraction>());
        var runs = output.GetFirstChild<M.Numerator>()!.Elements<M.Run>().ToArray();
        Assert.Equal(["x+42", "", "-y"], runs.Select(run => run.InnerText));
        Assert.Single(runs[0].Descendants<M.NormalText>());
        Assert.Single(runs[2].Descendants<W.Bold>());
        Assert.Equal("2", output.GetFirstChild<M.Denominator>()!.InnerText);
    }

    [Fact]
    public void ReplacesTwoSplitPlaceholdersThatShareARun()
    {
        var equation = new M.OfficeMath(
            new M.Run(new M.Text("{{A")),
            new M.Run(new M.Text("}}+{{B")),
            new M.Run(new M.Text("}}")),
            new M.Run(new M.Text("={{Unknown}}")));

        var result = Fill(new W.Paragraph(equation), new { A = 1, B = 123456 });

        Assert.Equal(["1", "+123456", "", "={{Unknown}}"], result.Descendants<M.Text>().Select(t => t.Text));
    }

    [Fact]
    public void DoesNotJoinPlaceholdersAcrossFractionParts()
    {
        var fraction = new M.Fraction(
            new M.Numerator(new M.Run(new M.Text("{{Val"))),
            new M.Denominator(new M.Run(new M.Text("ue}}+{{Unknown}}"))));

        var result = Fill(new W.Paragraph(new M.OfficeMath(fraction)), new { Value = 42 });

        Assert.Equal("{{Val", Assert.Single(result.Descendants<M.Numerator>()).InnerText);
        Assert.Equal("ue}}+{{Unknown}}", Assert.Single(result.Descendants<M.Denominator>()).InnerText);
    }

    private static W.Paragraph Fill(W.Paragraph paragraph, object data)
    {
        using var template = new MemoryStream();
        using (var document = WordprocessingDocument.Create(template, WordprocessingDocumentType.Document))
        {
            document.AddMainDocumentPart().Document = new W.Document(new W.Body(paragraph));
        }

        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template.ToArray(), data);
        output.Position = 0;
        using var filled = WordprocessingDocument.Open(output, false);
        return Assert.Single(filled.MainDocumentPart!.Document.Body!.Elements<W.Paragraph>());
    }
}
