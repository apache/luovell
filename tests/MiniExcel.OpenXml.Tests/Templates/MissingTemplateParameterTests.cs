using ClosedXML.Excel;

namespace MiniExcelLib.OpenXml.Tests.Templates;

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
    public void MissingListMemberRespectsTheSetting(bool ignoreMissing)
    {
        using var template = CreateTemplate("{{obj.Name}}", "Unit: {{obj.measure_unit8888}}");
        using var output = new MemoryStream();
        var input = new { obj = new[] { new { Name = "Bolt" }, new { Name = "Nut" } } };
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
