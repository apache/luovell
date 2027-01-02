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
using Xunit;

namespace Apache.Luovell.Tests.Word;

public class Issue1419Tests
{
    private enum Color { Red, Blue }

    private enum Level : byte { Low, High }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task SingleIntArrayWritesTheNumber(bool useAsync)
    {
        var values = new Dictionary<string, object> { ["uTotal"] = new[] { 5 } };
        Assert.Equal("Total: 5", await Render("Total: {{uTotal}}", values, useAsync));
    }

    public static TheoryData<object, string> Lists() => new()
    {
        { new[] { 5, 6 }, "5\n6" },
        { new List<int> { 5, 6 }, "5\n6" },
        { Enumerable.Range(5, 2), "5\n6" },
        { new int?[] { 5, null, 6 }, "5\n\n6" },
        { new[] { 5L, 6L }, "5\n6" },
        { new[] { 5m, 6m }, "5\n6" },
        { new sbyte[] { 5, -6 }, "5\n-6" },
        { new List<char> { 'a', 'b' }, "a\nb" },
        { new[] { true, false }, "True\nFalse" },
        { new[] { Color.Red, Color.Blue }, "Red\nBlue" },
        { new[] { Level.Low, Level.High }, "Low\nHigh" },
        { new[] { new DateTime(2024, 1, 2, 3, 4, 5), new DateTime(2024, 2, 3) }, "2024-01-02 03:04:05\n2024-02-03 00:00:00" },
        { Array.Empty<int>(), "" },
        { new[] { "5", "6" }, "5\n6" }
    };

    [Theory]
    [MemberData(nameof(Lists))]
    public async Task ListOfPlainValuesWritesOneItemPerLine(object list, string expected)
    {
        var values = new Dictionary<string, object> { ["Items"] = list };
        Assert.Equal(expected, await Render("{{Items}}", values, false));
        Assert.Equal(expected, await Render("{{Items}}", values, true));
    }

    [Theory]
    [InlineData("Total: {{Items}}.", "Total: 5\n6.")]
    [InlineData("{{Items}} of {{Name}}", "5\n6 of Bob")]
    [InlineData("{{Name}}: {{Items}}", "Bob: 5\n6")]
    [InlineData("Empty: {{None}}.", "Empty: .")]
    [InlineData("{{if({{Items}},!=,)if has {{Items}} endif}}", " has 5\n6 ")]
    [InlineData("{{if( {{Items}},!=,)if has {{Items}} endif}}", " has 5\n6 ")]
    public async Task TextAroundTheListIsKept(string template, string expected)
    {
        var values = new Dictionary<string, object> { ["Items"] = new[] { 5, 6 }, ["None"] = new int[0], ["Name"] = "Bob" };
        Assert.Equal(expected, await Render(template, values, false));
        Assert.Equal(expected, await Render(template, values, true));
    }

    [Fact]
    public async Task ListComparisonPreservesBothOperands()
    {
        var values = new Dictionary<string, object> { ["Items"] = new[] { 5 } };
        Assert.Equal("matched", await Render("{{if({{Items}},==,{{Items}})ifmatchedendif}}", values, false));
    }

    [Fact]
    public async Task ConditionDoesNotEnumerateTheListBeforeDisplay()
    {
        var reads = 0;
        IEnumerable<int> Items()
        {
            yield return ++reads;
        }

        var values = new Dictionary<string, object> { ["Items"] = Items() };
        var template = WordTemplate.Create(WordTemplate.Paragraph("{{if({{Items}},!=,)ifmatchedendif}}"),
            WordTemplate.Paragraph("{{Items}}"));
        var bytes = await WordTemplate.Render(template, values, true);
        using var stream = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(stream, false);
        Assert.Equal("matched1", document.MainDocumentPart!.Document.InnerText);
        Assert.Equal(1, reads);
    }

    [Fact]
    public async Task RepeatedTextHasWordBreaksBetweenNumbers()
    {
        var values = new Dictionary<string, object> { ["Items"] = new[] { 5, 6 }, ["Names"] = new[] { "Bob", "Ann" } };
        var template = WordTemplate.Create(WordTemplate.Paragraph("{{Items}} {{Names}}"));
        var bytes = await WordTemplate.Render(template, values, false);
        using var stream = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(stream, false);
        Assert.Equal(3, document.MainDocumentPart!.Document.Descendants<Break>().Count());
    }

    [Fact]
    public async Task ListInATableRowWritesOneItemPerLine()
    {
        var table = new Table(new TableProperties(), new TableGrid(new GridColumn()),
            new TableRow(new TableCell(WordTemplate.Paragraph("{{Rows.Scores}} by {{Rows.Name}}"))));
        var values = new { Rows = new[] { new { Scores = new[] { 1, 2 }, Name = "Bob" }, new { Scores = new[] { 3, 4 }, Name = "Ann" } } };
        Assert.Equal("1\n2 by Bob|3\n4 by Ann", await Render(table, values, false));
    }

    [Theory]
    [InlineData(new byte[] { 1, 2 }, "System.Byte[]")]
    [InlineData(new[] { 'a', 'b' }, "System.Char[]")]
    [InlineData("System.String", "System.String")]
    public async Task BinaryAndTextValuesAreNotLists(object value, string expected)
    {
        var values = new Dictionary<string, object> { ["Value"] = value };
        Assert.Equal(expected, await Render("{{Value}}", values, false));
    }

    private sealed class Pages : List<int>
    {
        public override string ToString() => "pages 1-3";
    }

    [Fact]
    public async Task CollectionWithItsOwnToStringKeepsThatText()
    {
        var values = new Dictionary<string, object> { ["Value"] = new Pages { 1, 2, 3 } };
        Assert.Equal("pages 1-3", await Render("{{Value}}", values, false));
    }

    private static Task<string> Render(string text, object values, bool useAsync) =>
        Render(WordTemplate.Paragraph(text), values, useAsync);

    private static async Task<string> Render(OpenXmlElement content, object values, bool useAsync)
    {
        var bytes = await WordTemplate.Render(WordTemplate.Create(content), values, useAsync);
        using var stream = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(stream, false);
        Assert.Empty(new OpenXmlValidator().Validate(document));
        return string.Join("|", document.MainDocumentPart!.Document.Descendants<Paragraph>()
            .Select(p => string.Concat(p.Descendants().Select(e => e is Break ? "\n" : e is Text t ? t.Text : ""))));
    }
}
