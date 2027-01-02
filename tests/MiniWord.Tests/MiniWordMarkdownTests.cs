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
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using Apache.Luovell;
using MiniWordEngine = Apache.Luovell.MiniWord;
using Xunit;

namespace MiniWord.Tests;

public class MiniWordMarkdownTests
{
    [Fact]
    public void WritesHeadingsAndParagraphsWithInlineFormatting()
    {
        using var document = Render("## A & B\r\nRead **this** and *that*\r\non one line.\r\n\r\nNext paragraph.");
        var part = document.MainDocumentPart!;
        var paragraphs = part.Document.Body!.Elements<Paragraph>().ToArray();
        Assert.Equal(new[] { "A & B", "Read this and that on one line.", "Next paragraph." }, paragraphs.Select(p => p.InnerText));
        var styleId = paragraphs[0].ParagraphProperties!.ParagraphStyleId!.Val!.Value;
        Assert.Equal("Heading2", styleId);
        var style = part.StyleDefinitionsPart!.Styles!.Elements<Style>().Single(s => s.StyleId == styleId);
        Assert.Equal(1, style.StyleParagraphProperties!.OutlineLevel!.Val!.Value);
        var runs = paragraphs[1].Elements<Run>();
        Assert.Equal("this", runs.Single(r => r.RunProperties?.Bold != null).InnerText);
        Assert.Equal("that", runs.Single(r => r.RunProperties?.Italic != null).InnerText);
        Assert.Equal(SpaceProcessingModeValues.Preserve, runs.First().GetFirstChild<Text>()!.Space!.Value);
    }

    [Fact]
    public void AppliesInlineFormattingAcrossSoftLineBreaks()
    {
        using var document = Render("Read **this\ncarefully** today");
        var paragraph = Assert.Single(document.MainDocumentPart!.Document.Body!.Elements<Paragraph>());
        Assert.Equal("Read this carefully today", paragraph.InnerText);
        Assert.Equal("this carefully", paragraph.Elements<Run>().Single(r => r.RunProperties?.Bold != null).InnerText);
    }

    [Fact]
    public void InlineFormattingStopsAtBlockBoundaries()
    {
        using var document = Render("Before **one\n# two**\nNext\n- item\nLast\nA | B\n--- | ---");
        var blocks = document.MainDocumentPart!.Document.Body!.ChildElements;
        Assert.Equal(new[] { "Before **one", "two**", "Next", "item", "Last", "AB" },
            blocks.Select(block => block.InnerText));
        Assert.IsType<Table>(blocks.Last());
    }

    [Fact]
    public void KeepsUnderscoresInsideBoldText()
    {
        using var document = Render("__my_value__");
        var run = Assert.Single(document.MainDocumentPart!.Document.Body!.Descendants<Run>());
        Assert.Equal("my_value", run.InnerText);
        Assert.NotNull(run.RunProperties?.Bold);
    }

    [Theory]
    [InlineData("https://example.org/Foo_(bar)")]
    [InlineData("https://example.org/Foo_(bar(baz))/more")]
    public void KeepsBalancedParenthesesInHyperlinkTargets(string target)
    {
        using var document = Render($"See [Wiki]({target}).");
        var part = document.MainDocumentPart!;
        var paragraph = Assert.Single(part.Document.Body!.Elements<Paragraph>());
        Assert.Equal("See Wiki.", paragraph.InnerText);
        var link = Assert.Single(paragraph.Elements<Hyperlink>());
        var relationship = Assert.Single(part.HyperlinkRelationships);
        Assert.Equal(relationship.Id, link.Id!.Value);
        Assert.Equal(target, relationship.Uri.AbsoluteUri);
    }

    [Fact]
    public void OnlyCreatesRelationshipsForWebLinks()
    {
        const string literal = "[local](file:///tmp/data) [relative](test) ![image](https://example.org/img)";
        using var document = Render("See [docs](https://example.org/?a=1&b=2) or " + literal);
        var part = document.MainDocumentPart!;
        var paragraph = Assert.Single(part.Document.Body!.Elements<Paragraph>());
        Assert.Equal("See docs or " + literal, paragraph.InnerText);
        var link = Assert.Single(paragraph.Elements<Hyperlink>());
        Assert.Equal("docs", Assert.Single(link.Elements<Run>()).InnerText);
        var relationship = Assert.Single(part.HyperlinkRelationships);
        Assert.Equal(relationship.Id, link.Id!.Value);
        Assert.True(relationship.IsExternal);
        Assert.Equal("https://example.org/?a=1&b=2", relationship.Uri.AbsoluteUri);
    }

    [Fact]
    public void KeepsStylesNumberingAndLinksInTheSameDocument()
    {
        using var document = Render("# [Title](https://example.org/)\n\n- [Item](https://example.org/item)");
        var part = document.MainDocumentPart!;
        Assert.NotNull(part.StyleDefinitionsPart);
        Assert.NotNull(part.NumberingDefinitionsPart);
        var targets = part.HyperlinkRelationships.ToDictionary(link => link.Id, link => link.Uri.AbsoluteUri);
        var links = part.Document.Body!.Descendants<Hyperlink>().Select(link => targets[link.Id!.Value!]);
        Assert.Equal(new[] { "https://example.org/", "https://example.org/item" }, links);
    }

    [Fact]
    public void UsesWordNumberingAndRestartsSeparateLists()
    {
        using var document = Render("- one\n- two\n3. three\n4. four\n\n1. again");
        var part = document.MainDocumentPart!;
        var paragraphs = part.Document.Body!.Elements<Paragraph>().ToArray();
        Assert.Equal(new[] { "one", "two", "three", "four", "again" }, paragraphs.Select(p => p.InnerText));
        var ids = paragraphs.Select(p => p.ParagraphProperties!.NumberingProperties!.NumberingId!.Val!.Value).ToArray();
        Assert.Equal(ids[0], ids[1]);
        Assert.Equal(ids[2], ids[3]);
        Assert.NotEqual(ids[2], ids[4]);
        var numbering = part.NumberingDefinitionsPart!.Numbering!;
        var instances = numbering.Elements<NumberingInstance>().ToDictionary(n => n.NumberID!.Value);
        var definitions = numbering.Elements<AbstractNum>().ToDictionary(n => n.AbstractNumberId!.Value);
        NumberFormatValues Format(int id) => definitions[instances[id].AbstractNumId!.Val!.Value]
            .Descendants<NumberingFormat>().Single().Val!.Value;
        Assert.Equal(NumberFormatValues.Bullet, Format(ids[0]));
        Assert.Equal(NumberFormatValues.Decimal, Format(ids[2]));
        Assert.Equal(3, instances[ids[2]].Descendants<StartOverrideNumberingValue>().Single().Val!.Value);
        Assert.Equal(1, instances[ids[4]].Descendants<StartOverrideNumberingValue>().Single().Val!.Value);
    }

    [Fact]
    public void TableKeepsEmptyCellsAndStopsAtDifferentColumnCounts()
    {
        using var document = Render("| Name | Notes |\n| --- | --- |\n| __Jane__ | |\nSam | _ready_\nx | y | z");
        var body = document.MainDocumentPart!.Document.Body!;
        var table = Assert.Single(body.Elements<Table>());
        var rows = table.Elements<TableRow>().ToArray();
        Assert.Equal(3, rows.Length);
        Assert.NotNull(rows[0].GetFirstChild<TableRowProperties>()!.GetFirstChild<TableHeader>());
        Assert.Equal(new[] { "Jane", "" }, rows[1].Elements<TableCell>().Select(c => c.InnerText));
        Assert.Single(rows[1].Descendants<Bold>());
        Assert.Single(rows[2].Descendants<Italic>());
        Assert.Equal("x | y | z", Assert.Single(body.Elements<Paragraph>()).InnerText);
    }

    [Theory]
    [InlineData("", "")]
    [InlineData("a | b\n--- | text", "a | b --- | text")]
    [InlineData("** one **", "** one **")]
    [InlineData("__ one__ and __two __", "__ one__ and __two __")]
    [InlineData("[Wiki](https://example.org/Foo_(bar)", "[Wiki](https://example.org/Foo_(bar)")]
    [InlineData("{{name}} <tag> **open user_id_code", "{{name}} <tag> **open user_id_code")]
    public void KeepsPlainTextWhenThereIsNoMatchingSyntax(string input, string expected)
    {
        using var document = Render(input);
        Assert.Equal(expected, Assert.Single(document.MainDocumentPart!.Document.Body!.ChildElements).InnerText);
    }

    [Fact]
    public void SavedFileCanBeUsedAsATemplateWithLiteralMarkdownValues()
    {
        var path = Path.GetTempFileName();
        try
        {
            MiniWordEngine.SaveAsByMarkdown(path, "{{title}}");
            using var output = new MemoryStream();
            MiniWordEngine.SaveAsByTemplate(output, path, new { title = "# **literal**" });
            output.Position = 0;
            using var result = WordprocessingDocument.Open(output, false);
            var body = result.MainDocumentPart!.Document.Body!;
            Assert.Equal("# **literal**", body.InnerText);
            Assert.Empty(body.Descendants<Bold>());
        }
        finally
        {
            File.Delete(path);
        }
    }

    private static WordprocessingDocument Render(string markdown)
    {
        var stream = new MemoryStream();
        stream.SaveAsByMarkdown(markdown);
        stream.Position = 0;
        var document = WordprocessingDocument.Open(stream, false);
        Assert.Empty(new OpenXmlValidator().Validate(document).Select(e => e.Description));
        return document;
    }
}
