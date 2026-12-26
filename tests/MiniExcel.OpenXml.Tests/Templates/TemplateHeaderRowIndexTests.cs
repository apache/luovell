using ClosedXML.Excel;
using System.Xml.Linq;

namespace MiniExcelLib.OpenXml.Tests.Templates;

public class TemplateHeaderRowIndexTests
{
    private readonly OpenXmlTemplater _templater = MiniExcelV2.Templaters.GetOpenXmlTemplater();

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task EmptyPrefixMatchingHeaderAfterGroupPreservesAdjacentRows(bool useAsync)
    {
        var people = new[]
        {
            new { Name = "Jack", NameSuffix = "" },
            new { Name = "Mike", NameSuffix = "" }
        }.ToList();

        await AssertRows(people, useAsync,
            ["@group", "{{people.Name}}", "@endgroup", "Start", "@header{{people.NameSuffix}}", "End"],
            ["Jack", "Mike", "Start", "End"]);
    }

    [Theory]
    [InlineData("", false)]
    [InlineData("", true)]
    [InlineData(null, false)]
    [InlineData(null, true)]
    public async Task EntirelySkippedHeaderAfterGroupRemovesOnlyOneTemplateRow(string? department, bool useAsync)
    {
        var people = new[]
        {
            new { Name = "Jack", Department = department },
            new { Name = "Mike", Department = department },
            new { Name = "Alice", Department = department }
        }.ToList();

        await AssertRows(people, useAsync,
            ["@group", "{{people.Name}}", "@endgroup", "Start", "@header{{people.Department}}", "End"],
            ["Jack", "Mike", "Alice", "Start", "End"]);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task PartiallySkippedUngroupedHeaderPreservesRows(bool beforeGroup, bool useAsync)
    {
        var people = new List<Dictionary<string, object?>>
        {
            new() { ["Name"] = "Jack", ["Department"] = "" },
            new() { ["Name"] = "Mike", ["Department"] = "HR" }
        };

        string[] template = beforeGroup
            ? ["Start", "@header{{people.Department}}", "@group", "{{people.Name}}", "@endgroup", "End"]
            : ["@group", "{{people.Name}}", "@endgroup", "Start", "@header{{people.Department}}", "End"];
        string[] expected = beforeGroup
            ? ["Start", "HR", "Jack", "Mike", "End"]
            : ["Jack", "Mike", "Start", "HR", "End"];

        await AssertRows(people, useAsync, template, expected);
    }

    [Fact]
    public async Task MissingHeaderMemberAfterGroupPreservesAdjacentRows()
    {
        var people = new[] { new { Name = "Jack" }, new { Name = "Mike" } }.ToList();

        await AssertRows(people, true,
            ["@group", "{{people.Name}}", "@endgroup", "Start", "@header{{people.Department}}", "End"],
            ["Jack", "Mike", "Start", "End"]);
    }

    private async Task AssertRows(object people, bool useAsync, string[] templateRows, string[] expected)
    {
        using var template = new MemoryStream();
        using (var workbook = new XLWorkbook())
        {
            var sheet = workbook.AddWorksheet("Sheet1");
            for (var index = 0; index < templateRows.Length; index++)
                sheet.Cell(index + 1, 1).Value = templateRows[index];
            workbook.SaveAs(template);
        }

        using var filled = new MemoryStream();
        if (useAsync)
            await _templater.FillTemplateAsync(filled, template, new { people });
        else
            _templater.FillTemplate(filled, template, new { people });

        // Validate the XML itself because spreadsheet readers may hide duplicate coordinates.
        filled.Position = 0;
        using (var archive = new ZipArchive(filled, ZipArchiveMode.Read, leaveOpen: true))
        {
            using var worksheet = archive.GetEntry("xl/worksheets/sheet1.xml")!.Open();
            var document = XDocument.Load(worksheet);
            var ns = document.Root!.Name.Namespace;
            var rows = document.Descendants(ns + "row").ToArray();
            Assert.Equal(Enumerable.Range(1, expected.Length).Select(i => i.ToString()),
                rows.Select(row => row.Attribute("r")!.Value));
            Assert.Equal(Enumerable.Range(1, expected.Length).Select(i => $"A{i}"),
                rows.SelectMany(row => row.Elements(ns + "c")).Select(cell => cell.Attribute("r")!.Value));
        }

        filled.Position = 0;
        using var result = new XLWorkbook(filled);
        var sheetResult = result.Worksheet(1);
        var actual = Enumerable.Range(1, sheetResult.LastRowUsed()!.RowNumber())
            .Select(row => sheetResult.Cell(row, 1).GetString()).ToArray();
        Assert.Equal(expected, actual);
    }
}
