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

using Apache.Luovell;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace Apache.Luovell.Tests.Word;

public class InvalidXmlCharacterTests
{
    [Theory]
    [InlineData("test\u0006test", "testtest")]
    [InlineData("\0a\u000Bb\u001F", "ab")]
    [InlineData("a\uFFFEb\uFFFF", "ab")]
    [InlineData("emoji \U0001F600 is kept", "emoji \U0001F600 is kept")]
    [InlineData("tab\tand <text> & \"quotes\" are kept", "tab\tand <text> & \"quotes\" are kept")]
    public async Task RemovesCharactersThatXmlDoesNotAllow(string value, string expected)
    {
        Assert.Equal(expected, await Render("{{Value}}", new { Value = value }));
    }

    [Fact]
    public async Task RemovesLoneSurrogates()
    {
        // not a theory, because attributes cannot store lone surrogates
        const string value = "lone \uD83D surrogates \uDE00\uD83D";

        Assert.Equal("lone  surrogates ", await Render("{{Value}}", new { Value = value }));
    }

    [Fact]
    public async Task RemovesThemFromAllKindsOfText()
    {
        const string value = "a\u0006b";

        Assert.Equal("abab", await Render("{{Value}}", new { Value = new[] { value, value } }));
        Assert.Equal("ab", await Render("{{Value}}", new { Value = new MiniWordColorText { Text = value } }));
        Assert.Equal("ab", await Render("{{Value}}", new { Value = new MiniWordHyperLink { Url = "https://example.com", Text = value } }));
        Assert.Equal("ab", await Render("{{Item.Name}}", new Dictionary<string, object> { ["Item"] = new Dictionary<string, object> { ["Name"] = value } }));
    }

    [Fact]
    public async Task RemovesThemFromHeadersAndFooters()
    {
        using var template = new MemoryStream();
        using (var document = WordprocessingDocument.Create(template, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new Document(new Body(WordTemplate.Paragraph("body")));
            main.AddNewPart<HeaderPart>().Header = new Header(WordTemplate.Paragraph("{{Value}}"));
            main.AddNewPart<FooterPart>().Footer = new Footer(WordTemplate.Paragraph("{{Value}}"));
        }

        var bytes = await WordTemplate.Render(template.ToArray(), new { Value = "a\u0006b" }, false);

        using var stream = new MemoryStream(bytes);
        using var result = WordprocessingDocument.Open(stream, false);
        Assert.Equal("ab", result.MainDocumentPart!.HeaderParts.Single().Header!.InnerText);
        Assert.Equal("ab", result.MainDocumentPart.FooterParts.Single().Footer!.InnerText);
    }

    private static async Task<string> Render(string text, object value)
    {
        var bytes = await WordTemplate.Render(WordTemplate.Create(WordTemplate.Paragraph(text)), value, false);

        using var stream = new MemoryStream(bytes);
        using var result = WordprocessingDocument.Open(stream, false);
        return result.MainDocumentPart!.Document!.Body!.InnerText;
    }
}
