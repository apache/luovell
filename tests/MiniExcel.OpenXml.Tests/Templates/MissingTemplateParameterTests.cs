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

namespace Apache.Luovell.OpenXml.Tests.Templates;

// https://github.com/apache/luovell/issues/1258
public class MissingTemplateParameterTests
{
    private readonly OpenXmlTemplater _templater = MiniExcelV2.Templaters.GetOpenXmlTemplater();

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void IgnoreMissingMemberKeepsOtherValuesInTheCell(bool useDictionary)
    {
        using var template = CreateTemplate("{{obj.measure_unit8888}}", "Unit: {{obj.Missing}}/{{obj.Name}}",
            "{{absent.Name}}{{obj.Details.Quantity}}", "{{obj.Details.Missing}}");
        using var output = new MemoryStream();
        var config = new OpenXmlConfiguration { IgnoreTemplateParameterMissing = true };

        _templater.FillTemplate(output, template, CreateInput(useDictionary), configuration: config);

        using var workbook = new XLWorkbook(output);
        var sheet = workbook.Worksheet(1);
        Assert.Equal("", sheet.Cell("A1").GetString());
        Assert.Equal("Unit: /Bolt", sheet.Cell("B1").GetString());
        Assert.Equal("12", sheet.Cell("C1").GetString());
        Assert.Equal("", sheet.Cell("D1").GetString());
        Assert.Single(sheet.RowsUsed());
    }

    [Theory]
    [InlineData(false, "obj.measure_unit8888")]
    [InlineData(true, "obj.measure_unit8888")]
    [InlineData(false, "obj.Details.Missing")]
    [InlineData(true, "obj.Details.Missing")]
    public async Task StrictModeReportsTheMissingPath(bool useDictionary, string path)
    {
        using var template = CreateTemplate("{{obj.Name}} / {{" + path + "}}");
        using var output = new MemoryStream();
        var config = new OpenXmlConfiguration { IgnoreTemplateParameterMissing = false };

        var error = await Assert.ThrowsAsync<KeyNotFoundException>(() =>
            _templater.FillTemplateAsync(output, template, CreateInput(useDictionary), configuration: config));

        Assert.Contains(path, error.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void StrictModeAcceptsNullMembersAndPreservesNumbers(bool useDictionary)
    {
        using var template = CreateTemplate("{{obj.Unit}}", "{{obj.Details.Quantity}}");
        using var output = new MemoryStream();
        var config = new OpenXmlConfiguration { IgnoreTemplateParameterMissing = false };

        _templater.FillTemplate(output, template, CreateInput(useDictionary), configuration: config);

        using var workbook = new XLWorkbook(output);
        var sheet = workbook.Worksheet(1);
        Assert.Equal("", sheet.Cell("A1").GetString());
        Assert.Equal(12, sheet.Cell("B1").GetDouble());
    }

    [Fact]
    public void DictionaryEntriesCanStillBeRepeatedAsRows()
    {
        using var template = CreateTemplate("{{items.Key}}", "{{items.Value}}");
        using var output = new MemoryStream();
        var items = new Dictionary<string, int> { ["Bolt"] = 12, ["Nut"] = 6 };

        _templater.FillTemplate(output, template, new { items });

        using var workbook = new XLWorkbook(output);
        var sheet = workbook.Worksheet(1);
        Assert.Equal("Bolt", sheet.Cell("A1").GetString());
        Assert.Equal(12, sheet.Cell("B1").GetDouble());
        Assert.Equal("Nut", sheet.Cell("A2").GetString());
        Assert.Equal(6, sheet.Cell("B2").GetDouble());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MissingNestedMemberInARepeatedRowRespectsTheSetting(bool ignoreMissing)
    {
        using var template = CreateTemplate("{{items.Name}}", "Unit: {{obj.measure_unit8888}}{{items.Unit}}");
        using var output = new MemoryStream();
        var items = new[] { new { Name = "Bolt" }, new { Name = "Nut" } };
        var input = new { obj = new { Name = "Parts" }, items };
        var config = new OpenXmlConfiguration { IgnoreTemplateParameterMissing = ignoreMissing };

        void Fill() => _templater.FillTemplate(output, template, input, configuration: config);
        if (!ignoreMissing)
        {
            var error = Assert.Throws<KeyNotFoundException>(Fill);
            Assert.Contains("obj.measure_unit8888", error.Message);
            return;
        }

        Fill();
        using var workbook = new XLWorkbook(output);
        var sheet = workbook.Worksheet(1);
        Assert.Equal("Bolt", sheet.Cell("A1").GetString());
        Assert.Equal("Unit: ", sheet.Cell("B1").GetString());
        Assert.Equal("Nut", sheet.Cell("A2").GetString());
        Assert.Equal("Unit: ", sheet.Cell("B2").GetString());
    }

    [Theory]
    [InlineData("{{obj.Missing}}{{items.Name}}", false)]
    [InlineData("{{items.Name}}{{obj.Missing}}", false)]
    [InlineData("{{obj.Missing}}{{items.Name}}", true)]
    [InlineData("{{items.Name}}{{obj.Missing}}", true)]
    public void StrictModeChecksMissingMembersInEitherPlaceholderOrder(string cell, bool emptyCollection)
    {
        using var template = CreateTemplate(cell);
        using var output = new MemoryStream();
        var items = new[] { new { Name = "Bolt" } };
        var input = new { obj = new { Name = "Parts" }, items = emptyCollection ? items.Take(0) : items };
        var config = new OpenXmlConfiguration { IgnoreTemplateParameterMissing = false };

        var error = Assert.Throws<KeyNotFoundException>(() =>
            _templater.FillTemplate(output, template, input, configuration: config));

        Assert.Contains("obj.Missing", error.Message);
    }

    [Fact]
    public void IgnoringMissingMembersKeepsOtherValuesAfterACollectionPlaceholder()
    {
        using var template = CreateTemplate("{{items.Name}}{{obj.Missing}} / {{obj.Name}}", "{{items.Name}}{{others.Name}}");
        using var output = new MemoryStream();
        var items = new[] { new { Name = "Bolt" }, new { Name = "Nut" } };
        var input = new { obj = new { Name = "Parts" }, items, others = new[] { new { Name = "Other" } } };
        var config = new OpenXmlConfiguration { IgnoreTemplateParameterMissing = true };

        _templater.FillTemplate(output, template, input, configuration: config);

        using var workbook = new XLWorkbook(output);
        var sheet = workbook.Worksheet(1);
        Assert.Equal("Bolt / Parts", sheet.Cell("A1").GetString());
        Assert.Equal("Nut / Parts", sheet.Cell("A2").GetString());
        Assert.Equal("Bolt", sheet.Cell("B1").GetString());
        Assert.Equal("Nut", sheet.Cell("B2").GetString());
    }

    private static object CreateInput(bool useDictionary)
    {
        if (useDictionary)
        {
            var obj = new Dictionary<string, object?> { ["Name"] = "Bolt", ["Unit"] = null, ["Details"] = new { Quantity = 12 } };
            return new { obj };
        }

        var details = new Dictionary<string, int> { ["Quantity"] = 12 };
        return new { obj = new { Name = "Bolt", Unit = (string?)null, Details = details } };
    }

    private static MemoryStream CreateTemplate(params string[] cells)
    {
        using var workbook = new XLWorkbook();
        var sheet = workbook.AddWorksheet("Sheet1");
        for (var i = 0; i < cells.Length; i++)
            sheet.Cell(1, i + 1).Value = cells[i];

        var template = new MemoryStream();
        workbook.SaveAs(template);
        return template;
    }
}
