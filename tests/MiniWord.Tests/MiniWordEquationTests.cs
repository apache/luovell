// Licensed to the Apache Software Foundation (ASF) under one
// or more contributor license agreements.  See the NOTICE file
// distributed with this work for additional information
// regarding copyright ownership.  The ASF licenses this file
// to you under the Apache License, Version 2.0 (the
// "License"); you may not use this file except in compliance
// with the License.  You may obtain a copy of the License at
//
//   http://www.apache.org/licenses/LICENSE-2.0
//
// Unless required by applicable law or agreed to in writing,
// software distributed under the License is distributed on an
// "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY
// KIND, either express or implied.  See the License for the
// specific language governing permissions and limitations
// under the License.

using DocumentFormat.OpenXml.Packaging;
using Xunit;
using M = DocumentFormat.OpenXml.Math;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace Apache.Luovell.Tests.Word;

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
    public void RepeatsTableRowsWhenOnlyTheEquationContainsAPlaceholder()
    {
        var equation = new M.OfficeMath(
            new M.Run(new M.Text("{{Items.")),
            new M.Run(new M.Text("Value}}")));

        var rows = FillTable(equation);

        Assert.Equal(["1", "2"], rows.Select(row => Assert.Single(row.Descendants<M.OfficeMath>()).InnerText));
    }

    [Fact]
    public void DoesNotRepeatRowsForTextSplitAcrossFractionParts()
    {
        var fraction = new M.Fraction(
            new M.Numerator(new M.Run(new M.Text("{{Items."))),
            new M.Denominator(new M.Run(new M.Text("Value}}"))));

        var row = Assert.Single(FillTable(new M.OfficeMath(fraction)));

        Assert.Equal("{{Items.", Assert.Single(row.Descendants<M.Numerator>()).InnerText);
        Assert.Equal("Value}}", Assert.Single(row.Descendants<M.Denominator>()).InnerText);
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

    private static W.TableRow[] FillTable(M.OfficeMath equation)
    {
        var row = new W.TableRow(new W.TableCell(new W.Paragraph(equation)));
        var template = WordTemplate.Create(new W.Table(row));
        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template, new { Items = new[] { new { Value = 1 }, new { Value = 2 } } });
        output.Position = 0;
        using var filled = WordprocessingDocument.Open(output, false);
        return filled.MainDocumentPart!.Document.Descendants<W.TableRow>().ToArray();
    }

    private static W.Paragraph Fill(W.Paragraph paragraph, object data)
    {
        var template = WordTemplate.Create(paragraph);
        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template, data);
        output.Position = 0;
        using var filled = WordprocessingDocument.Open(output, false);
        return Assert.Single(filled.MainDocumentPart!.Document.Body!.Elements<W.Paragraph>());
    }
}
