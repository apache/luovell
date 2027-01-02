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

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using Vml = DocumentFormat.OpenXml.Vml;

namespace Apache.Luovell.Tests.Word;

public class MiniWordPlaceholderTests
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
    public void SaveAsByTemplate_KeepsTrailingTextInItsBoldRun()
    {
        var template = new Paragraph(
            new Run(new Text("From {{na")),
            new Run(new RunProperties(new Bold()), new Text("me}} IMPORTANT")));

        var paragraph = Assert.Single(RenderParagraphs(new { name = "Ada" }, template));

        Assert.Collection(paragraph.Elements<Run>(),
            first =>
            {
                Assert.Equal("From Ada", first.InnerText);
                Assert.Null(first.RunProperties?.Bold);
            },
            second =>
            {
                Assert.Equal(" IMPORTANT", second.InnerText);
                Assert.NotNull(second.RunProperties?.Bold);
                Assert.Equal(SpaceProcessingModeValues.Preserve, second.GetFirstChild<Text>()!.Space?.Value);
            });
    }

    [Fact]
    public void SaveAsByTemplate_ReplacesSplitPlaceholderAfterCompletePlaceholder()
    {
        var paragraph = Render(new { first = "Ada", second = "Bob" }, "{{first}} to {{sec", "ond}}");

        Assert.Equal("Ada to Bob", paragraph.InnerText);
    }

    [Fact]
    public void SaveAsByTemplate_ReplacesBothNestedPropertiesWhenSecondIsSplit()
    {
        var paragraph = Render(new { person = new { first = "Ada", last = "Lovelace" } },
            "From {{person.first}} to {{person.la", "st}}");

        Assert.Equal("From Ada to Lovelace", paragraph.InnerText);
    }

    [Fact]
    public void SaveAsByTemplate_KeepsUnmatchedOpeningBracesInTheirParagraph()
    {
        var paragraphs = RenderParagraphs(new { name = "Ada" },
            WordTemplate.Paragraph("Example {{"), WordTemplate.Paragraph("Next {{name}}"));

        Assert.Collection(paragraphs,
            first => Assert.Equal("Example {{", first.InnerText),
            second => Assert.Equal("Next Ada", second.InnerText));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("Ada")]
    public void SaveAsByTemplate_UsesCurrentForeachItemInTextBox(string rootName)
    {
        var items = new[] { new { name = "N1" }, new { name = "N2" } };
        object values = rootName == null ? new { items } : new { items, name = rootName };
        var paragraph = WordTemplate.Paragraph("Item {{name}}");
        var textBox = new Vml.TextBox(new TextBoxContent(WordTemplate.Paragraph("Box: {{name}}")));
        paragraph.Append(new Run(new Picture(new Vml.Shape(textBox))));

        var paragraphs = RenderParagraphs(values,
            WordTemplate.Paragraph("@foreach {{items}}"),
            paragraph,
            WordTemplate.Paragraph("@endforeach"));

        Assert.Equal(new[] { "Item N1", "Item N2" },
            paragraphs.Select(p => p.Elements<Run>().First().InnerText));
        Assert.Equal(new[] { "Box: N1", "Box: N2" },
            paragraphs.Select(p => Assert.Single(p.Descendants<TextBoxContent>()).InnerText));
    }

    [Fact]
    public void SaveAsByTemplate_PreservesSpacesAcrossRuns()
    {
        var paragraph = Render(new { start = "11-may-2025", end = "11-may-2026" },
            "From", "  {{sta", "rt}}  ", "to ", "{{end}}");

        Assert.Equal("From  11-may-2025  to 11-may-2026", paragraph.InnerText);
        foreach (var expected in new[] { "  11-may-2025", "  ", "to " })
        {
            var text = Assert.Single(paragraph.Descendants<Text>(), t => t.Text == expected);
            Assert.Equal(SpaceProcessingModeValues.Preserve, text.Space?.Value);
        }
    }

    [Fact]
    public void SaveAsByTemplate_PreservesSpacesNextToAFormattedForeach()
    {
        var template = new Paragraph(
            new Run(new Text("Guests")),
            new Run(new Text("  ")),
            new Run(new Text("{{foreach")),
            new Run(new RunProperties(new Bold()), new Text("{{Items.Name}}")),
            new Run(new Text("endforeach}}")));
        var values = new Dictionary<string, object>
        {
            ["Items"] = new List<MiniWordForeach> { new() { Value = new() { ["Name"] = "Ada" } } }
        };

        var paragraph = Assert.Single(RenderParagraphs(values, template));

        Assert.Equal("Guests  Ada", paragraph.InnerText);
        var spaces = Assert.Single(paragraph.Descendants<Text>(), t => t.Text == "  ");
        Assert.Equal(SpaceProcessingModeValues.Preserve, spaces.Space?.Value);
        Assert.Equal("Ada", Assert.Single(paragraph.Elements<Run>(), r => r.RunProperties?.Bold != null).InnerText);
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
        => Assert.Single(RenderParagraphs(values, new Paragraph(runs.Select(text => new Run(new Text(text))))));

    private static Paragraph[] RenderParagraphs(object values, params Paragraph[] paragraphs)
    {
        var template = WordTemplate.Create(paragraphs);

        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template, values);
        output.Position = 0;
        using var result = WordprocessingDocument.Open(output, false);
        return result.MainDocumentPart!.Document.Body!.Elements<Paragraph>().ToArray();
    }
}
