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
            workbook.SaveAs(template);
        }

        var values = new
        {
            a = new[] { new { name = "Tom" } },
            b = new[] { new { name = "A & B <{{a.name}}>", active = true, count = 17 } }
        };
        using var filled = new MemoryStream();
        MiniExcelV2.Templaters.GetOpenXmlTemplater().FillTemplate(filled, template, values);

        using var result = new XLWorkbook(filled);
        var output = result.Worksheet(1);
        Assert.Equal("Tom", output.Cell("A1").GetString());
        Assert.Equal("A & B <{{a.name}}>", output.Cell("B1").GetString());
        Assert.True(output.Cell("C1").GetBoolean());
        Assert.Equal("Count: 17", output.Cell("D1").GetString());
        Assert.Equal(17d, output.Cell("E1").GetDouble());
        Assert.Equal("Tom", output.Cell("F1").GetString());
    }

    [Theory]
    [InlineData(null, true)]
    [InlineData("", false)]
    [InlineData("Sue", false)]
    public void SingleItemGroupDistinguishesNullFromEmptyString(string? name, bool blank)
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

        var values = new { a = new[] { new { name = "Tom" } }, b = new[] { new { name } } };
        using var output = new MemoryStream();
        MiniExcelV2.Templaters.GetOpenXmlTemplater().FillTemplate(output, template, values);
        using var result = new XLWorkbook(output);
        var row = result.Worksheet(1);
        row.Cell("D1").FormulaA1 = "ISBLANK(B1)";
        Assert.Equal(blank, row.Cell("D1").GetBoolean());
        Assert.Equal("Name: " + name, row.Cell("C1").GetString());
    }
}
