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

using Apache.Luovell.Core.Attributes;
using ClosedXML.Excel;

namespace Apache.Luovell.OpenXml.Tests.Issues;

public class Issue1334Tests
{
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task SingleItemGroupsKeepTheirOwnFields(bool useAsync)
    {
        var groups = new[]
        {
            new { group = 1, checkdate = "2022-01-14", name = "Tom" },
            new { group = 2, checkdate = "2022-01-15", name = "Sue" }
        }.GroupBy(x => x.group).ToArray();

        using var template = new MemoryStream();
        using (var workbook = new XLWorkbook())
        {
            var sheet = workbook.AddWorksheet("Sheet1");
            sheet.Cell("A1").Value = "Date 1";
            sheet.Cell("B1").Value = "{{a.checkdate}}";
            sheet.Cell("C1").Value = "Date 2";
            sheet.Cell("D1").Value = "{{b.checkdate}}";
            sheet.Cell("A2").Value = "Author 1";
            sheet.Cell("B2").Value = "{{a.name}}";
            sheet.Cell("C2").Value = "Author 2";
            sheet.Cell("D2").Value = "{{b.name}}";
            workbook.SaveAs(template);
        }

        var values = new { a = groups[0], b = groups[1] };
        var templater = MiniExcelV2.Templaters.GetOpenXmlTemplater();
        using var filled = new MemoryStream();
        if (useAsync)
            await templater.FillTemplateAsync(filled, template, values);
        else
            templater.FillTemplate(filled, template, values);

        using var result = new XLWorkbook(filled);
        var output = result.Worksheet(1);
        Assert.Equal("2022-01-14", output.Cell("B1").GetString());
        Assert.Equal("2022-01-15", output.Cell("D1").GetString());
        Assert.Equal("Tom", output.Cell("B2").GetString());
        Assert.Equal("Sue", output.Cell("D2").GetString());
    }

    [Fact]
    public void AnotherGroupCannotReplaceTheRowsOfTheFirst()
    {
        using var template = new MemoryStream();
        using (var workbook = new XLWorkbook())
        {
            var sheet = workbook.AddWorksheet("Sheet1");
            sheet.Cell("A1").Value = "{{a.name}}";
            sheet.Cell("B1").Value = "{{b.name}}";
            sheet.Cell("A2").Value = "End";
            workbook.SaveAs(template);
        }

        var values = new
        {
            a = new[] { new { name = "Tom" }, new { name = "Lisa" } },
            b = Array.Empty<object>()
        };
        using var filled = new MemoryStream();
        MiniExcelV2.Templaters.GetOpenXmlTemplater().FillTemplate(filled, template, values);

        using var result = new XLWorkbook(filled);
        var output = result.Worksheet(1);
        Assert.Equal("Tom", output.Cell("A1").GetString());
        Assert.Equal("Lisa", output.Cell("A2").GetString());
        Assert.Equal("End", output.Cell("A3").GetString());
        Assert.True(output.Cell("B1").IsEmpty());
        Assert.True(output.Cell("B2").IsEmpty());
    }

    [Fact]
    public void FieldsFromAnotherGroupKeepTheirTypesAndLiteralText()
    {
        using var template = new MemoryStream();
        using (var workbook = new XLWorkbook())
        {
            var sheet = workbook.AddWorksheet("Sheet1");
            sheet.Cell("A1").Value = "{{a.name}}";
            sheet.Cell("B1").Value = "{{b.name}}";
            sheet.Cell("C1").Value = "{{b.active}}";
            sheet.Cell("D1").Value = "Count: {{b.count}}";
            sheet.Cell("E1").Value = "{{b.count}}";
            sheet.Cell("F1").Value = "{{a.name}}";
            sheet.Cell("G1").Value = "Row {{$rowindex}}";
            workbook.SaveAs(template);
        }

        var values = new
        {
            a = new[] { new { name = "Tom" } },
            b = new[] { new { name = "A & B <{{a.name}}> {{$rowindex}}", active = true, count = 17 } }
        };
        using var filled = new MemoryStream();
        MiniExcelV2.Templaters.GetOpenXmlTemplater().FillTemplate(filled, template, values);

        using var result = new XLWorkbook(filled);
        var output = result.Worksheet(1);
        Assert.Equal("Tom", output.Cell("A1").GetString());
        Assert.Equal("A & B <{{a.name}}> {{$rowindex}}", output.Cell("B1").GetString());
        Assert.True(output.Cell("C1").GetBoolean());
        Assert.Equal("Count: 17", output.Cell("D1").GetString());
        Assert.Equal(17d, output.Cell("E1").GetDouble());
        Assert.Equal("Tom", output.Cell("F1").GetString());
        Assert.Equal("Row 1", output.Cell("G1").GetString());
    }

    private sealed class Person
    {
        [MiniExcelFormat("yyyy")]
        public DateTime Time { get; } = new(2022, 1, 15);
    }

    [Fact]
    public void SecondaryHeaderParticipatesInDuplicateDetection()
    {
        using var template = new MemoryStream();
        using (var workbook = new XLWorkbook())
        {
            var sheet = workbook.AddWorksheet("Sheet1");
            for (var i = 1; i <= 3; i++)
            {
                sheet.Cell(i, 1).Value = "{{a.name}}";
                sheet.Cell(i, 2).Value = i == 1 ? "@header{{b.name}}" : "@header{{c.name}}";
            }
            workbook.SaveAs(template);
        }

        using var filled = new MemoryStream();
        MiniExcelV2.Templaters.GetOpenXmlTemplater().FillTemplate(filled, template, new
        {
            a = new[] { new { name = "Tom" } },
            b = new[] { new { name = "Sue" } },
            c = new[] { new { name = "Ann" } }
        });

        using var result = new XLWorkbook(filled);
        var output = result.Worksheet(1);
        Assert.Equal("Sue", output.Cell("B1").GetString());
        Assert.Equal("Ann", output.Cell("B2").GetString());
        Assert.True(output.Cell("B3").IsEmpty());
    }

    [Fact]
    public void SecondaryNestedDateKeepsItsFormat()
    {
        CheckSecondary(new[] { new { Person = new Person() } }, "Person.Time", "2022");
    }

    private sealed class FormattedDates
    {
        [MiniExcelFormat("yyyy")]
        public Dictionary<string, object> Dates { get; } = new()
        {
            ["Time"] = new DateTime(2022, 1, 15),
            ["Nested"] = new Dictionary<string, object> { ["Time"] = new DateTime(2023, 3, 1) },
            ["Event"] = new FormattedEvent()
        };
    }

    private sealed class FormattedEvent
    {
        [MiniExcelFormat("MM-dd")]
        public DateTime Time { get; } = new(2022, 1, 15);
    }

    [Theory]
    [InlineData("Dates.Time", "2022")]
    [InlineData("Dates.Nested.Time", "2023")]
    [InlineData("Dates.Event.Time", "01-15")]
    public void SecondaryDictionaryKeepsTheNearestPropertyFormat(string path, string expected)
    {
        CheckSecondary(new[] { new FormattedDates() }, path, expected);
    }

    [Fact]
    public void SecondaryDataRowResolvesNestedAndDottedColumns()
    {
        using var table = new DataTable();
        table.Columns.Add("Person", typeof(object));
        table.Rows.Add(new { Name = "Sue" });
        CheckSecondary(table, "Person.Name", "Sue");
        table.Columns.Add("Person.Name");
        table.Rows[0]["Person.Name"] = "Ann";
        CheckSecondary(table, "Person.Name", "Ann");
    }

    [Theory]
    [InlineData(false, "Sue", "Ann", "Ann")]
    [InlineData(true, "Sue", "Ann", "Sue")]
    [InlineData(false, "Sue", null, "Sue")]
    [InlineData(true, null, "Ann", null)]
    public void SecondaryDictionaryUsesCollectionKeyOrder(bool dottedFirst, string? nested, string? dotted, string? expected)
    {
        var person = new Dictionary<string, object?> { ["Name"] = nested };
        var item = dottedFirst
            ? new Dictionary<string, object?> { ["Person.Name"] = dotted, ["Person"] = person }
            : new Dictionary<string, object?> { ["Person"] = person, ["Person.Name"] = dotted };
        CheckSecondary(new[] { item }, "Person.Name", expected);
    }

    [Fact]
    public void NullAncestorCannotHideExplicitSecondaryKey()
    {
        var item = new Dictionary<string, object?>
        {
            ["Person.Address.Name"] = "Sue",
            ["Person"] = new { Address = (object?)null }
        };
        CheckSecondary(new[] { item }, "Person.Address.Name", "Sue");
    }

    private static void CheckSecondary(object b, string path, string? expected)
    {
        using var template = new MemoryStream();
        using (var workbook = new XLWorkbook())
        {
            var sheet = workbook.AddWorksheet("Sheet1");
            sheet.Cell("A1").Value = "{{a.name}}";
            sheet.Cell("B1").Value = "{{b." + path + "}}";
            sheet.Cell("C1").Value = "Value: {{b." + path + "}}";
            workbook.SaveAs(template);
        }

        using var filled = new MemoryStream();
        MiniExcelV2.Templaters.GetOpenXmlTemplater().FillTemplate(filled, template, new { a = new[] { new { name = "Tom" } }, b });
        using var result = new XLWorkbook(filled);
        var output = result.Worksheet(1);
        if (expected is null)
            Assert.True(output.Cell("B1").IsEmpty());
        else
            Assert.Equal(expected, output.Cell("B1").GetString());
        Assert.Equal("Value: " + expected, output.Cell("C1").GetString());
    }

    [Theory]
    [InlineData(null, true)]
    [InlineData("", false)]
    [InlineData("Sue", false)]
    public void SingleItemGroupDistinguishesNullFromEmptyString(string? name, bool blank)
    {
        CheckGroups(new[] { new { name = "Tom" } }, new[] { new { name } }, name ?? "", blank);
    }

    [Fact]
    public void NullItemAndDbNullAreBlankButMissingKeysRemainText()
    {
        var first = new[] { new { name = "Tom" } };
        CheckGroups(first, new object?[] { null }, "", true);
        CheckGroups(first, new[] { new Dictionary<string, object?> { ["name"] = DBNull.Value } }, "", true);
        CheckGroups(first, new[] { new Dictionary<string, object?>() }, "", false);
    }

    [Fact]
    public void SingleRowTableAndSingleItemGroupKeepTheirValues()
    {
        using var table = new DataTable();
        table.Columns.Add("name");
        table.Rows.Add("Tom");
        CheckGroups(table, new[] { new { name = "Sue" } }, "Sue", false);
        table.Rows[0]["name"] = "Sue";
        CheckGroups(new[] { new { name = "Tom" } }, table, "Sue", false);
        CheckGroups(new object?[] { null }, table, "Sue", false, firstBlank: true);
    }

    [Fact]
    public void LeadingNullItemStaysBlankWhenAnotherGroupSuppliesTheRow()
    {
        CheckGroups(new object?[] { null }, new[] { new { name = "Sue" } }, "Sue", false, firstBlank: true);
    }

    private static void CheckGroups(object a, object b, string expected, bool blank, bool firstBlank = false)
    {
        using var template = new MemoryStream();
        using (var book = new XLWorkbook())
        {
            var sheet = book.AddWorksheet("Data");
            sheet.Cell("A1").Value = "{{a.name}}";
            sheet.Cell("B1").Value = "{{b.name}}";
            sheet.Cell("C1").Value = "Name: {{b.name}}";
            book.SaveAs(template);
        }

        using var output = new MemoryStream();
        MiniExcelV2.Templaters.GetOpenXmlTemplater().FillTemplate(output, template, new { a, b });
        using var result = new XLWorkbook(output);
        var sheetResult = result.Worksheet(1);
        sheetResult.Cell("D1").FormulaA1 = "ISBLANK(B1)";
        sheetResult.Cell("E1").FormulaA1 = "COUNTIF(B1:B1,\"<>\")";
        sheetResult.Cell("F1").FormulaA1 = "ISBLANK(A1)";
        Assert.Equal(firstBlank, sheetResult.Cell("F1").GetBoolean());
        Assert.Equal(firstBlank ? "" : "Tom", sheetResult.Cell("A1").GetString());
        Assert.Equal(expected, sheetResult.Cell("B1").GetString());
        Assert.Equal("Name: " + expected, sheetResult.Cell("C1").GetString());
        Assert.Equal(blank, sheetResult.Cell("D1").GetBoolean());
        Assert.Equal(blank ? 0 : 1, sheetResult.Cell("E1").GetDouble());
    }
}
