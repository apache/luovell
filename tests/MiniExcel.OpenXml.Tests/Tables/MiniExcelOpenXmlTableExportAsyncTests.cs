using System.Xml;
using System.Xml.Linq;
using ClosedXML.Excel;
using Apache.Luovell.Core.Enums;
using Apache.Luovell.OpenXml.Styles;

namespace Apache.Luovell.OpenXml.Tests.Tables;

public class MiniExcelOpenXmlTableExportAsyncTests
{
    private readonly OpenXmlExporter _exporter = MiniExcelV2.Exporters.GetOpenXmlExporter();
    private readonly OpenXmlImporter _importer = MiniExcelV2.Importers.GetOpenXmlImporter();

    private class Weld
    {
        public int Id { get; set; }
        public string? Name { get; set; }
        public double Depth { get; set; }
    }

    private class IndexedWeld
    {
        [MiniExcelColumnIndex(0)]
        public int Id { get; set; }

        [MiniExcelColumnIndex(2)]
        public double Depth { get; set; }
    }

    private static readonly Weld[] Welds =
    [
        new() { Id = 1, Name = "first", Depth = 0.1 },
        new() { Id = 2, Name = "second", Depth = 0.2 }
    ];

    private async Task<MemoryStream> ExportAsync(object value, OpenXmlConfiguration configuration, bool printHeader = true)
    {
        var stream = new MemoryStream();
        await _exporter.ExportAsync(stream, value, printHeader, configuration: configuration);
        stream.Position = 0;
        return stream;
    }

    [Fact]
    public async Task DataIsWrittenAsATableInTheChosenStyleAsync()
    {
        var configuration = new OpenXmlConfiguration
        {
            TableStyles = TableStyles.None,
            Table = new OpenXmlTableOptions { Name = "Welds", Style = "TableStyleMedium15", ShowFilterButton = false }
        };

        using var stream = await ExportAsync(Welds, configuration);
        using var workbook = new XLWorkbook(stream);
        var table = workbook.Worksheet(1).Tables.Single();

        Assert.Equal("Welds", table.Name);
        Assert.Equal("A1:C3", table.RangeAddress.ToString());
        Assert.Equal(["Id", "Name", "Depth"], table.Fields.Select(f => f.Name));
        Assert.Equal(XLTableTheme.TableStyleMedium15, table.Theme);
        Assert.False(table.ShowAutoFilter);
        Assert.True(table.ShowRowStripes);
        Assert.Null(workbook.Worksheet(1).AutoFilter.Range);

        stream.Position = 0;
        var rows = await _importer.QueryTableAsync(stream, tableName: "Welds").ToListAsync();
        Assert.Equal(2, rows.Count);
        Assert.Equal("second", (string)rows[1].Name);
    }

    [Fact]
    public async Task HeaderStyleAppliesWithoutCellStylesAsync()
    {
        var configuration = new OpenXmlConfiguration
        {
            TableStyles = TableStyles.None,
            StyleOptions = new OpenXmlStyleOptions
            {
                HeaderStyle = new OpenXmlHeaderStyle
                {
                    WrapText = true,
                    HorizontalAlignment = HorizontalCellAlignment.Center,
                    VerticalAlignment = VerticalCellAlignment.Center,
                    RowHeight = 45,
                }
            },
            Table = new OpenXmlTableOptions { Style = "TableStyleMedium15" }
        };

        using var stream = await ExportAsync(Welds, configuration);
        using var workbook = new XLWorkbook(stream);
        var sheet = workbook.Worksheet(1);
        var header = sheet.Cell("A1").Style;

        Assert.True(header.Alignment.WrapText);
        Assert.Equal(XLAlignmentHorizontalValues.Center, header.Alignment.Horizontal);
        Assert.Equal(XLAlignmentVerticalValues.Center, header.Alignment.Vertical);
        Assert.Equal(XLFillPatternValues.None, header.Fill.PatternType);
        Assert.Equal(45, sheet.Row(1).Height);
        Assert.False(sheet.Cell("A2").Style.Alignment.WrapText);
    }

    [Fact]
    public async Task EachSheetGetsItsOwnTableAsync()
    {
        var sheets = new Dictionary<string, object> { ["First"] = Welds, ["Second"] = Welds.Take(1) };

        using var stream = await ExportAsync(sheets, new OpenXmlConfiguration { Table = new OpenXmlTableOptions() });
        using var workbook = new XLWorkbook(stream);

        Assert.Equal("Table1", workbook.Worksheet("First").Tables.Single().Name);
        Assert.Equal("A1:C3", workbook.Worksheet("First").Tables.Single().RangeAddress.ToString());
        Assert.Equal("Table2", workbook.Worksheet("Second").Tables.Single().Name);
        Assert.Equal("A1:C2", workbook.Worksheet("Second").Tables.Single().RangeAddress.ToString());
        Assert.True(workbook.Worksheet("First").Tables.Single().ShowAutoFilter);
    }

    [Fact]
    public async Task HeaderWithoutDataStillMakesATableAsync()
    {
        using var stream = await ExportAsync(Array.Empty<Weld>(), new OpenXmlConfiguration { Table = new OpenXmlTableOptions() });
        using var workbook = new XLWorkbook(stream);

        Assert.Equal("A1:C2", workbook.Worksheet(1).Tables.Single().RangeAddress.ToString());
    }

    [Fact]
    public async Task TableWithoutHeaderRowAsync()
    {
        using var stream = await ExportAsync(Welds, new OpenXmlConfiguration { Table = new OpenXmlTableOptions() }, printHeader: false);
        using var workbook = new XLWorkbook(stream);
        var table = workbook.Worksheet(1).Tables.Single();

        Assert.False(table.ShowHeaderRow);
        Assert.Equal("A1:C2", table.RangeAddress.ToString());
    }

    [Fact]
    public async Task ColumnGapsAreRejectedAsync()
    {
        IndexedWeld[] rows = [new() { Id = 1, Depth = 0.1 }];

        await Assert.ThrowsAsync<NotSupportedException>(() => ExportAsync(rows, new OpenXmlConfiguration { Table = new OpenXmlTableOptions() }));
    }

    [Theory]
    [InlineData("My Welds")]
    [InlineData("")]
    [InlineData("1Welds")]
    [InlineData("Welds[")]
    [InlineData("Welds\n")]
    [InlineData("R")]
    [InlineData("c")]
    [InlineData("A1")]
    [InlineData("xfd1048576")]
    [InlineData("R1C1")]
    [InlineData("RC")]
    [InlineData("R5")]
    [InlineData("C12")]
    public async Task InvalidTableNameIsRejectedAsync(string name)
    {
        var configuration = new OpenXmlConfiguration { Table = new OpenXmlTableOptions { Name = name } };

        await Assert.ThrowsAsync<ArgumentException>(() => ExportAsync(Welds, configuration));
    }

    [Fact]
    public async Task TooLongTableNameIsRejectedAsync()
    {
        var configuration = new OpenXmlConfiguration { Table = new OpenXmlTableOptions { Name = new string('W', 256) } };

        await Assert.ThrowsAsync<ArgumentException>(() => ExportAsync(Welds, configuration));
    }

    [Theory]
    [InlineData(@"\Welds")]
    [InlineData("_Welds.2026")]
    [InlineData("XFE1")]
    [InlineData("A1Welds")]
    [InlineData("Rows")]
    public async Task ValidTableNameIsAcceptedAsync(string name)
    {
        var configuration = new OpenXmlConfiguration { Table = new OpenXmlTableOptions { Name = name } };

        using var stream = await ExportAsync(Welds, configuration);
        var rows = await _importer.QueryTableAsync(stream, tableName: name).ToListAsync();
        Assert.Equal(2, rows.Count);
    }

    [Fact]
    public async Task InsertingASheetWithATableIsRejectedAsync()
    {
        using var stream = await ExportAsync(Welds, new OpenXmlConfiguration());
        var configuration = new OpenXmlConfiguration { FastMode = true, Table = new OpenXmlTableOptions() };

        await Assert.ThrowsAsync<NotSupportedException>(() => _exporter.InsertSheetAsync(stream, Welds, "Second", configuration: configuration));
    }

    [Fact]
    public async Task CopyingAndAddingASheetWithATableIsRejectedAsync()
    {
        using var stream = await ExportAsync(Welds, new OpenXmlConfiguration());
        var configuration = new OpenXmlConfiguration { Table = new OpenXmlTableOptions() };

        await Assert.ThrowsAsync<NotSupportedException>(() => _exporter.CopyAndAddSheetAsync(stream, new MemoryStream(), Welds, "Second", configuration: configuration));
    }

    [Fact]
    public async Task HeadersWithLineBreaksAndBlanksMatchTheirTableColumnsAsync()
    {
        string[] headers = ["Weld\nDepth", " Lead", "Tab\tbed "];
        var rows = new[] { headers.ToDictionary(h => h, object (h) => h.Length) };

        using var stream = await ExportAsync(rows, new OpenXmlConfiguration { Table = new OpenXmlTableOptions() });
        using var archive = new ZipArchive(stream);
        XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        XDocument Part(string name)
        {
            using var entry = archive.GetEntry(name)!.Open();
            return XDocument.Load(entry);
        }

        // Excel trims a <t> without xml:space="preserve", and turns line breaks and tabs in an attribute into spaces,
        // like XDocument does, so a column name keeps them only escaped
        var headerCells = Part("xl/worksheets/sheet1.xml").Descendants(main + "row").First().Descendants(main + "t").ToList();
        Assert.Equal(headers, headerCells.Select(t => t.Value));
        Assert.All(headerCells.Skip(1), t => Assert.Equal("preserve", (string?)t.Attribute(XNamespace.Xml + "space")));

        var columnNames = Part("xl/tables/table1.xml").Descendants(main + "tableColumn").Select(c => XmlConvert.DecodeName((string)c.Attribute("name")!));
        Assert.Equal(headers, columnNames);
    }

    [Fact]
    public async Task CustomTableNameIsSuffixedOnLaterSheetsAsync()
    {
        var sheets = new Dictionary<string, object> { ["First"] = Welds, ["Second"] = Welds };

        using var stream = await ExportAsync(sheets, new OpenXmlConfiguration { Table = new OpenXmlTableOptions { Name = "ID" } });
        using var workbook = new XLWorkbook(stream);

        Assert.Equal(["ID", "ID_2"], workbook.Worksheets.Select(w => w.Tables.Single().Name));
    }

    [Fact]
    public async Task InsertingASheetKeepsTheExistingTablesAsync()
    {
        using var stream = await ExportAsync(Welds, new OpenXmlConfiguration { Table = new OpenXmlTableOptions() });

        await _exporter.InsertSheetAsync(stream, Welds, "Second", configuration: new OpenXmlConfiguration { FastMode = true });

        stream.Position = 0;
        var rows = await _importer.QueryTableAsync(stream, tableName: "Table1").ToListAsync();
        Assert.Equal(2, rows.Count);
    }
}
