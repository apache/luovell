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
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace Apache.Luovell.Tests.Word;

public class MiniWordTableTests
{
    [Fact]
    public void EachListSuppliesItsOwnFieldsUntilTheLongestListEnds()
    {
        var data = new
        {
            Authors = new[] { new { Name = "Ada", Id = 1 } },
            Editors = new[] { new { Name = "Eve" }, new { Name = "Eli" }, new { Name = "Ed" } },
            Reviewers = new[] { new { Name = "Sam" }, new { Name = "Jo" } }
        };

        var rows = Render(data, "{{Authors.Name}}", "{{Editors.Name}}", "{{Authors.Id}}", "{{Reviewers.Name}}");

        Assert.Equal(3, rows.Length);
        Assert.Equal(new[] { "Ada", "Eve", "1", "Sam" }, rows[0]);
        Assert.Equal(new[] { "", "Eli", "", "Jo" }, rows[1]);
        Assert.Equal(new[] { "", "Ed", "", "" }, rows[2]);
    }

    [Fact]
    public void EqualLengthListsPairItemsByPosition()
    {
        var data = new Dictionary<string, object>
        {
            ["Left"] = Enumerable.Range(1, 2).Select(id => new { Id = id }),
            ["Right"] = new[] { new { Id = 20 }, new { Id = 10 } }
        };

        var rows = Render(data, "{{Left.Id}}", "{{Right.Id}}");

        Assert.Equal(2, rows.Length);
        Assert.Equal(new[] { "1", "20" }, rows[0]);
        Assert.Equal(new[] { "2", "10" }, rows[1]);
    }

    [Fact]
    public void TwoListsCanShareACellAndUseNestedPaths()
    {
        var data = new Dictionary<string, object>
        {
            ["Team"] = new { Leads = new[] { new { Name = "Ada" }, new { Name = "Sam" } } },
            ["Editors"] = new[] { new Dictionary<string, object> { ["Name"] = "Eve" } }
        };

        var rows = Render(data, "{{Team.Leads.Name}} / {{Editors.Name}}", "{{Team.Leads.Name}}");

        Assert.Equal(2, rows.Length);
        Assert.Equal(new[] { "Ada / Eve", "Ada" }, rows[0]);
        Assert.Equal(new[] { "Sam / ", "Sam" }, rows[1]);
    }

    [Fact]
    public void NestedPropertiesAreResolvedOnEachListItem()
    {
        var data = new
        {
            Authors = new[] { new { Profile = new { Name = "Ada" } }, new { Profile = new { Name = "Sam" } } },
            Editors = new[] { new { Name = "Eve" } }
        };

        var rows = Render(data, "{{Authors.Profile.Name}}", "{{Editors.Name}}");

        Assert.Equal(new[] { "Ada", "Eve" }, rows[0]);
        Assert.Equal(new[] { "Sam", "" }, rows[1]);
    }

    [Fact]
    public void StringCollectionKeepsOtherFieldsInTheSameRun()
    {
        var data = new
        {
            Authors = new[] { new { Names = new[] { "Ada" } }, new { Names = new[] { "Lin", "Jo" } } },
            Editors = new[] { new { Name = "Eve" }, new { Name = "Eli" } }
        };

        var rows = Render(data, "{{Authors.Names}} / {{Editors.Name}}");

        Assert.Equal("Ada / Eve", rows[0][0]);
        Assert.Equal("Lin / Eli\nJo / Eli", rows[1][0]);
    }

    [Fact]
    public void MissingListItemClearsTheWholeInlineForeach()
    {
        var details = new List<MiniWordForeach>
        {
            new() { Value = new() { ["Name"] = "Ada" } }
        };
        var data = new
        {
            Authors = new[] { new { Details = details } },
            Editors = new[] { new { Name = "Eve" }, new { Name = "Eli" } }
        };

        const string loop = "{{foreach{{Authors.Details.Name}}endforeach}}";
        var rows = Render(data, loop, "{{Editors.Name}}", "[" + loop + "]");

        Assert.Equal(new[] { "Ada", "Eve", "[Ada]" }, rows[0]);
        Assert.Equal(new[] { "", "Eli", "[]" }, rows[1]);
    }

    [Fact]
    public void EmptyFirstListLeavesOtherListsAndSharedValuesInPlace()
    {
        var data = new
        {
            Title = "Report",
            Team = new { Name = "West" },
            Authors = Array.Empty<object>(),
            Editors = new[] { new { Name = "Eve" }, new { Name = "Eli" } }
        };

        var rows = Render(data, "{{Title}}", "{{Team.Name}}", "{{Authors.Name}}", "{{Editors.Name}}");

        Assert.Equal(2, rows.Length);
        Assert.Equal(new[] { "Report", "West", "", "Eve" }, rows[0]);
        Assert.Equal(new[] { "Report", "West", "", "Eli" }, rows[1]);
    }

    [Fact]
    public void EmptyListsRemoveOnlyTheTemplateRow()
    {
        var data = new { Authors = Array.Empty<object>(), Editors = Array.Empty<object>() };

        Assert.Empty(Render(data, "{{Authors.Name}}", "{{Editors.Name}}"));
        Assert.Empty(Render(data, "{{Authors.Name}}"));
    }

    [Fact]
    public void SingleListKeepsFieldsTogetherInTemplateOrder()
    {
        var data = new { Items = new[] { new { Id = 1, Name = "Pen" }, new { Id = 2, Name = "Book" } } };

        var rows = Render(data, "{{Items.Name}}", "#{{Items.Id}}");

        Assert.Equal(2, rows.Length);
        Assert.Equal(new[] { "Pen", "#1" }, rows[0]);
        Assert.Equal(new[] { "Book", "#2" }, rows[1]);
    }

    private static string[][] Render(object data, params string[] cells)
    {
        static TableRow Row(params string[] values) =>
            new(values.Select(value => new TableCell(WordTemplate.Paragraph(value))));

        var template = WordTemplate.Create(new Table(Row("Header"), Row(cells), Row("Footer")));
        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template, data);
        output.Position = 0;
        using var result = WordprocessingDocument.Open(output, false);
        var rows = result.MainDocumentPart!.Document.Descendants<TableRow>().ToArray();
        Assert.Equal("Header", rows.First().InnerText);
        Assert.Equal("Footer", rows.Last().InnerText);
        static string CellText(TableCell cell) => string.Concat(cell.Descendants()
            .Where(element => element is Text or Break)
            .Select(element => element is Break ? "\n" : element.InnerText));

        return rows[1..^1].Select(row => row.Elements<TableCell>().Select(CellText).ToArray()).ToArray();
    }
}
