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

using Apache.Luovell.Core.Reflection;
using Apache.Luovell.Core.WriteAdapters;

namespace Apache.Luovell.Csv.Tests.Issues;

// https://github.com/apache/luovell/issues/1225
public class Issue1225Tests
{
    private readonly CsvExporter _csvExporter = MiniExcelV2.Exporters.GetCsvExporter();

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CopiedMappingsKeepTheirSourceColumnsAfterFilteringAndReordering(bool useReader)
    {
        using var table = new DataTable();
        table.Columns.Add("Secret");
        table.Columns.Add("Id");
        table.Columns.Add("FullName").Caption = "Name";
        table.Rows.Add("private", "1", "Ada");
        using var reader = table.CreateDataReader();
        var configuration = new CsvConfiguration
        {
            DynamicColumns =
            [
                new DynamicExcelColumn("Secret") { Ignore = true },
                new DynamicExcelColumn(useReader ? "FullName" : "Name") { Index = 0, Name = "Customer" }
            ]
        };

        var adapter = MiniExcelWriteAdapterFactory.GetWriteAdapter(useReader ? reader : table, configuration);
        var mappings = adapter.GetColumns()!.Select(m => new MiniExcelColumnMapping
        {
            Key = m.Key,
            ExcelColumnName = m.ExcelColumnName,
            ExcelColumnIndex = m.ExcelColumnIndex
        }).ToList();

        Assert.Equal(["Customer", "Id"], mappings.Select(m => m.ExcelColumnName));
        var row = Assert.Single(adapter.GetRows(mappings));
        Assert.Equal(["Ada", "1"], row.Select(cell => cell.Value));
        Assert.Equal([2, 1], mappings.Select(m => Assert.IsType<int>(m.Key)));
    }

    [Fact]
    public void SelectedReaderFieldsWithTheSameNameKeepDistinctValues()
    {
        using var path = AutoDeletingPath.Create(FileType.Csv);
        using var connection = Db.GetConnection();
        using var reader = connection.ExecuteReader("SELECT 0 AS Skip, 1 AS Id, 2 AS Id");
        var configuration = new CsvConfiguration
        {
            DynamicColumnFirst = true,
            DynamicColumns = [new DynamicExcelColumn("Id")]
        };

        _csvExporter.Export(path.FilePath, reader, configuration: configuration);

        Assert.Equal(["Id,Id", "1,2"], File.ReadAllLines(path.FilePath));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReaderOmitsIgnoredHeaderAndReadsOriginalOrdinals(bool selectColumns)
    {
        using var path = AutoDeletingPath.Create(FileType.Csv);
        using var table = new DataTable();
        table.Columns.Add("Id");
        table.Columns.Add("Secret");
        table.Columns.Add("Name");
        table.Rows.Add("1", "private", "Ada");
        using var reader = table.CreateDataReader();
        var configuration = new CsvConfiguration
        {
            DynamicColumnFirst = selectColumns,
            DynamicColumns =
            [
                new DynamicExcelColumn("Id"),
                new DynamicExcelColumn("Secret") { Ignore = true },
                new DynamicExcelColumn("Name") { Hidden = true }
            ]
        };

        _csvExporter.Export(path.FilePath, reader, configuration: configuration);

        Assert.Equal(["Id,Name", "1,Ada"], File.ReadAllLines(path.FilePath));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public async Task ExplicitIndexesPreserveEmptyFields(bool useReader, bool alwaysQuote)
    {
        using var path = AutoDeletingPath.Create(FileType.Csv);
        using var table = new DataTable();
        table.Columns.Add("Id");
        table.Columns.Add("Name");
        table.Rows.Add("1", "Ada");
        using var reader = table.CreateDataReader();
        var configuration = new CsvConfiguration
        {
            AlwaysQuote = alwaysQuote,
            DynamicColumns = [new DynamicExcelColumn("Id") { Index = 2 }]
        };

        await _csvExporter.ExportAsync(path.FilePath, useReader ? reader : table, configuration: configuration);

        string[] expected = alwaysQuote
            ? ["\"Name\",\"\",\"Id\"", "\"Ada\",\"\",\"1\""]
            : ["Name,,Id", "Ada,,1"];
        Assert.Equal(expected, await File.ReadAllLinesAsync(path.FilePath));
    }

    [Theory]
    [InlineData(true, "\r\n")]
    [InlineData(false, "")]
    public async Task IgnoringAllColumnsWritesNoDataRowsAndLeavesReaderUntouched(bool printHeader, string expected)
    {
        using var path = AutoDeletingPath.Create(FileType.Csv);
        using var table = new DataTable();
        table.Columns.Add("Secret");
        table.Rows.Add("private");
        using var reader = table.CreateDataReader();
        var configuration = new CsvConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("Secret") { Ignore = true }]
        };

        var rows = await _csvExporter.ExportAsync(path.FilePath, reader, printHeader, configuration: configuration);

        Assert.Equal(0, rows);
        Assert.Equal(expected, await File.ReadAllTextAsync(path.FilePath));
        Assert.True(reader.Read());
        Assert.Equal("private", reader.GetString(0));
    }

    [Fact]
    public void AppendingWithAllColumnsIgnoredLeavesFileUnchanged()
    {
        using var path = AutoDeletingPath.Create(FileType.Csv);
        const string original = "Id\r\n1\r\n";
        File.WriteAllText(path.FilePath, original);
        using var table = new DataTable();
        table.Columns.Add("Secret");
        table.Rows.Add("private");
        var configuration = new CsvConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("Secret") { Ignore = true }]
        };

        var rows = _csvExporter.Append(path.FilePath, table, configuration: configuration);

        Assert.Equal(0, rows);
        Assert.Equal(original, File.ReadAllText(path.FilePath));
    }

    [Theory]
    [InlineData("Column1", false, "Column2,Column3\r\nB01,C02\r\nB02,C03\r\n")]
    [InlineData("Column1", true, "Column2,Column3\r\nB01,C02\r\nB02,C03\r\n")]
    [InlineData("Column2", false, "Column1,Column3\r\nA00,C02\r\nA01,C03\r\n")]
    [InlineData("Column2", true, "Column1,Column3\r\nA00,C02\r\nA01,C03\r\n")]
    public async Task IgnoredDataTableColumnIsLeftOut(string ignoredColumn, bool useAsync, string expected)
    {
        var configuration = new CsvConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn(ignoredColumn) { Ignore = true }]
        };

        Assert.Equal(expected, await ExportAsync(configuration, useAsync));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task DataTableWithoutIgnoredColumnsWritesEveryColumn(bool useAsync)
    {
        var configuration = new CsvConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("Column3") { Name = "Renamed" }]
        };

        Assert.Equal(
            "Column1,Column2,Renamed\r\nA00,B01,C02\r\nA01,B02,C03\r\n",
            await ExportAsync(configuration, useAsync));
    }

    private async Task<string> ExportAsync(CsvConfiguration configuration, bool useAsync)
    {
        using var path = AutoDeletingPath.Create(FileType.Csv);
        using var table = new DataTable();
        table.Columns.Add("Column1", typeof(string));
        table.Columns.Add("Column2", typeof(string));
        table.Columns.Add("Column3", typeof(string));
        table.Rows.Add("A00", "B01", "C02");
        table.Rows.Add("A01", "B02", "C03");

        var rowsWritten = useAsync
            ? await _csvExporter.ExportAsync(path.FilePath, table, configuration: configuration)
            : _csvExporter.Export(path.FilePath, table, configuration: configuration);

        Assert.Equal(2, rowsWritten);
        return await File.ReadAllTextAsync(path.FilePath);
    }
}
