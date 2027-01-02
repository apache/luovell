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

namespace Apache.Luovell.Tests.Word;

public class MiniWordLeadingSpaceTests
{
    [Theory]
    [InlineData("{{name}}", " hello", " hello")]
    [InlineData("  {{name}}", "hello", "  hello")]
    [InlineData("{{if(1,==,1)if  helloendif}}", "unused", "  hello")]
    [InlineData("{{name}}", "   ", "   ")]
    public void PreservesSpacesAtTheStartOfRenderedText(string placeholder, string name, string expected)
    {
        var paragraph = Render(placeholder, name);

        Assert.Equal(expected, paragraph.InnerText);
        var text = Assert.Single(paragraph.Descendants<Text>(), t => t.Text.Length > 0);
        Assert.Equal(SpaceProcessingModeValues.Preserve, text.Space?.Value);
    }

    [Fact]
    public void PreservesIndentedLinesInAList()
    {
        var paragraph = Render("{{name}}", new[] { "first", "  second" });

        Assert.Single(paragraph.Descendants<Break>());
        var first = Assert.Single(paragraph.Descendants<Text>(), t => t.Text == "first");
        var second = Assert.Single(paragraph.Descendants<Text>(), t => t.Text == "  second");
        Assert.Null(first.Space);
        Assert.Equal(SpaceProcessingModeValues.Preserve, second.Space?.Value);
    }

    [Theory]
    [InlineData(" world")]
    [InlineData("world ")]
    public void PreservesBoundarySpacesInTheRunAfterASplitPlaceholder(string suffix)
    {
        var template = new Paragraph(new Run(new Text("{{na")), new Run(new Text("me}}" + suffix)));
        var paragraph = Render(template, "hello");

        Assert.Equal("hello" + suffix, paragraph.InnerText);
        var tail = Assert.Single(paragraph.Descendants<Text>(), text => text.Text == suffix);
        Assert.Equal(SpaceProcessingModeValues.Preserve, tail.Space?.Value);
    }

    private static Paragraph Render(string placeholder, object name) =>
        Render(new Paragraph(new Run(new Text(placeholder))), name);

    private static Paragraph Render(Paragraph paragraph, object name)
    {
        var template = WordTemplate.Create(paragraph);
        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template, new { name });
        output.Position = 0;
        using var result = WordprocessingDocument.Open(output, false);
        return Assert.Single(result.MainDocumentPart!.Document.Body!.Elements<Paragraph>());
    }
}
