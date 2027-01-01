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

using System.Xml.Linq;
using ClosedXML.Excel;
using Apache.Luovell.OpenXml.Models;
using Apache.Luovell.OpenXml.Tests.Utils;
using Apache.Luovell.Tests.Common.Utils;

namespace Apache.Luovell.OpenXml.Tests.Issues;

// https://github.com/apache/luovell/issues/1225
public class Issue1225Tests
{
    private static readonly XNamespace Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private readonly OpenXmlImporter _excelImporter = MiniExcelV2.Importers.GetOpenXmlImporter();
    private readonly OpenXmlExporter _excelExporter = MiniExcelV2.Exporters.GetOpenXmlExporter();

    [Theory]
    [InlineData("reader")]
    [InlineData("table")]
    [InlineData("poco")]
    [InlineData("dictionary")]
    public async Task OutputLayoutPreservesHiddenColumnsAndIndexGaps(string source)
    {
        using var path = AutoDeletingPath.Create();
        using var table = new DataTable();
        table.Columns.Add("Id");
        table.Columns.Add("Secret");
        table.Columns.Add("Name");
        table.Rows.Add("1", "private", "Ada");
        using var reader = table.CreateDataReader();
        object values = source switch
        {
            "reader" => reader,
            "table" => table,
            "poco" => new[] { new { Id = "1", Secret = "private", Name = "Ada" } },
            _ => new[] { new Dictionary<string, object> { ["Id"] = "1", ["Secret"] = "private", ["Name"] = "Ada" } }
        };
        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns =
            [
                new DynamicExcelColumn("Id") { Index = 2, Width = 20 },
                new DynamicExcelColumn("Secret") { Ignore = true, Index = 4, Width = 40 },
                new DynamicExcelColumn("Name") { Hidden = true, Width = 15 }
            ],
            AutoFilter = true,
            FastMode = true,
            EnableAutoWidth = true,
            EnableWriteNullValueCell = false
        };

        await _excelExporter.ExportAsync(path.FilePath, values, configuration: configuration);

        var sheet = LoadSheet(path.FilePath);
        Assert.Equal("A1:C2", sheet.Descendants(Ns + "dimension").Single().Attribute("ref")?.Value);
        Assert.Equal("A1:C2", sheet.Descendants(Ns + "autoFilter").Single().Attribute("ref")?.Value);
        Assert.Equal(["1", "0", "0"], sheet.Descendants(Ns + "col").Select(c => c.Attribute("hidden")?.Value));
        var widths = ReadWidths(path.FilePath);
        Assert.Equal((1, 15d), widths[0]);
        Assert.Equal((3, 20d), widths[2]);
        Assert.Equal([["A1=Name", "C1=Id"], ["A2=Ada", "B2=", "C2=1"]], ReadCells(path.FilePath));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task IgnoredDataTableColumnIsLeftOutOfHeaderAndRows(bool useAsync)
    {
        using var path = AutoDeletingPath.Create();
        await ExportAsync(path.FilePath, GetIssueConfiguration(), useAsync);

        Assert.Equal(
            [
                ["A1=Column2", "B1=名称"],
                ["A2=B01", "B2=C02"],
                ["A3=B02", "B3=C03"]
            ],
            ReadCells(path.FilePath));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task IgnoredDataTableColumnIsNotCountedInDimension(bool useAsync)
    {
        using var path = AutoDeletingPath.Create();
        await ExportAsync(path.FilePath, GetIssueConfiguration(), useAsync);

        Assert.Equal("A1:B3", SheetHelper.GetFirstSheetDimensionRefValue(path.FilePath));
        Assert.Equal("A1:B3", LoadSheet(path.FilePath).Descendants(Ns + "autoFilter").Single().Attribute("ref")?.Value);
    }

    [Fact]
    public void IgnoringAllColumnsWritesAnEmptySheetAndLeavesReaderUntouched()
    {
        using var path = AutoDeletingPath.Create();
        using var table = new DataTable();
        table.Columns.Add("Secret");
        table.Rows.Add("private");
        using var reader = table.CreateDataReader();
        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("Secret") { Ignore = true }]
        };

        var rows = _excelExporter.Export(path.FilePath, reader, configuration: configuration);

        Assert.Equal([0], rows);
        Assert.Empty(LoadSheet(path.FilePath).Descendants(Ns + "row"));
        Assert.True(reader.Read());
        Assert.Equal("private", reader.GetString(0));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task EmptySourceWithoutHeadersKeepsAValidRangeWhenOneColumnRemains(bool useReader)
    {
        using var path = AutoDeletingPath.Create();
        using var table = new DataTable();
        table.Columns.Add("Id");
        table.Columns.Add("Secret");
        using var reader = table.CreateDataReader();
        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("Secret") { Ignore = true }],
            FastMode = true,
            AutoFilter = true
        };

        var rows = await _excelExporter.ExportAsync(path.FilePath, useReader ? reader : table, printHeader: false, configuration: configuration);

        Assert.Equal([0], rows);
        var sheet = LoadSheet(path.FilePath);
        Assert.Equal("A1", sheet.Descendants(Ns + "dimension").Single().Attribute("ref")?.Value);
        Assert.Equal("A1", sheet.Descendants(Ns + "autoFilter").Single().Attribute("ref")?.Value);
        Assert.Empty(sheet.Descendants(Ns + "row"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task WidthsStayWithTheirColumnsWhenDataTableColumnIsIgnored(bool useAsync)
    {
        using var path = AutoDeletingPath.Create();
        await ExportAsync(path.FilePath, GetIssueConfiguration(), useAsync);

        Assert.Equal([(1, 10d), (2, 30d)], ReadWidths(path.FilePath));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public async Task IgnoredColumnWithAutoWidthAndFastModeGivesReadableFile(bool useAsync, bool useReader)
    {
        using var path = AutoDeletingPath.Create();
        var configuration = GetIssueConfiguration();
        configuration.EnableAutoWidth = true;
        configuration.FastMode = true;
        await ExportAsync(path.FilePath, configuration, useAsync, useReader);

        var rows = _excelImporter.Query(path.FilePath, hasHeaderRow: true).Cast<IDictionary<string, object>>().ToList();
        Assert.Equal(2, rows.Count);
        Assert.Equal(["Column2", "名称"], rows[0].Keys);
        Assert.Equal(["B01", "C02"], rows[0].Values);
        Assert.Equal(["B02", "C03"], rows[1].Values);

        Assert.Equal("A1:B3", SheetHelper.GetFirstSheetDimensionRefValue(path.FilePath));
        Assert.Equal([(1, 10d), (2, 30d)], ReadWidths(path.FilePath));

        using var workbook = new XLWorkbook(path.FilePath);
        Assert.Equal("C03", workbook.Worksheet(1).Cell("B3").GetString());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task IgnoredMiddleDataTableColumnKeepsValuesUnderTheirHeaders(bool useAsync)
    {
        using var path = AutoDeletingPath.Create();
        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns =
            [
                new DynamicExcelColumn("Column2") { Ignore = true },
                new DynamicExcelColumn("Column3") { Width = 30 }
            ]
        };
        await ExportAsync(path.FilePath, configuration, useAsync);

        Assert.Equal(
            [
                ["A1=Column1", "B1=Column3"],
                ["A2=A00", "B2=C02"],
                ["A3=A01", "B3=C03"]
            ],
            ReadCells(path.FilePath));
        Assert.Equal([(2, 30d)], ReadWidths(path.FilePath));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task DataTableWithoutIgnoredColumnsWritesEveryColumn(bool useAsync)
    {
        using var path = AutoDeletingPath.Create();
        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns =
            [
                new DynamicExcelColumn("Column2") { Width = 10 },
                new DynamicExcelColumn("Column3") { Name = "名称", Width = 30 }
            ]
        };
        await ExportAsync(path.FilePath, configuration, useAsync);

        Assert.Equal(
            [
                ["A1=Column1", "B1=Column2", "C1=名称"],
                ["A2=A00", "B2=B01", "C2=C02"],
                ["A3=A01", "B3=B02", "C3=C03"]
            ],
            ReadCells(path.FilePath));
        Assert.Equal("A1:C3", SheetHelper.GetFirstSheetDimensionRefValue(path.FilePath));
        Assert.Equal([(2, 10d), (3, 30d)], ReadWidths(path.FilePath));
    }

    private static OpenXmlConfiguration GetIssueConfiguration() => new()
    {
        DynamicColumns =
        [
            new DynamicExcelColumn("Column1") { Ignore = true },
            new DynamicExcelColumn("Column2") { Width = 10 },
            new DynamicExcelColumn("Column3") { Name = "名称", Width = 30 }
        ],
        AutoFilter = true
    };

    private async Task ExportAsync(string path, OpenXmlConfiguration configuration, bool useAsync, bool useReader = false)
    {
        using var table = new DataTable();
        table.Columns.Add("Column1", typeof(string));
        table.Columns.Add("Column2", typeof(string));
        table.Columns.Add("Column3", typeof(string));
        table.Rows.Add("A00", "B01", "C02");
        table.Rows.Add("A01", "B02", "C03");

        using var reader = useReader ? table.CreateDataReader() : null;
        object source = useReader ? reader! : table;
        var rowsWritten = useAsync
            ? await _excelExporter.ExportAsync(path, source, configuration: configuration)
            : _excelExporter.Export(path, source, configuration: configuration);

        Assert.Equal([2], rowsWritten);
    }

    private static XDocument LoadSheet(string path) => XDocument.Parse(SheetHelper.GetZipFileContent(path, "xl/worksheets/sheet1.xml"));

    // Lists the cells that are in the xml, so that extra ones without a header show up too
    private static string[][] ReadCells(string path)
    {
        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheet(1);

        return LoadSheet(path)
            .Descendants(Ns + "row")
            .Select(row => row.Elements(Ns + "c")
                .Select(c => c.Attribute("r")!.Value)
                .Select(r => $"{r}={sheet.Cell(r).GetString()}")
                .ToArray())
            .ToArray();
    }

    private static (int Column, double Width)[] ReadWidths(string path) => LoadSheet(path)
        .Descendants(Ns + "col")
        .Select(col => (
            (int)col.Attribute("min")!,
            Math.Round((double)col.Attribute("width")! - ExcelColumnWidth.Aptos11Padding, 6)))
        .ToArray();
}
