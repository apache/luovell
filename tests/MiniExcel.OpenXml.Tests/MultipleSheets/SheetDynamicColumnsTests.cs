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

namespace Apache.Luovell.OpenXml.Tests.MultipleSheets;

public class SheetDynamicColumnsTests
{
    [Fact]
    public void ExportUsesEachSheetKeyForHeadersOrderAndWidths()
    {
        var rows = new[] { new { Id = 7, Name = "Ada" } };
        var sheets = new Dictionary<string, object>
        {
            ["people"] = rows,
            ["owners"] = rows,
            ["archive"] = rows,
            ["other"] = rows,
            ["raw"] = rows
        };
        DynamicExcelColumn[] defaults = [new DynamicExcelColumn("Name") { Name = "Full name", Width = 16 }];
        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns = defaults,
            DynamicSheets =
            [
                new DynamicExcelSheetAttribute("owners")
                {
                    DynamicColumns = [new DynamicExcelColumn("Name") { Name = "Owner", Index = 1, Width = 20 }]
                },
                new DynamicExcelSheetAttribute("people")
                {
                    Name = "Contacts",
                    DynamicColumns = [new DynamicExcelColumn("Name") { Name = "Contact", Index = 0, Width = 32 }]
                },
                new DynamicExcelSheetAttribute("archive") { Name = "History" },
                new DynamicExcelSheetAttribute("raw") { DynamicColumns = [] }
            ]
        };

        using var stream = new MemoryStream();
        MiniExcelV2.Exporters.GetOpenXmlExporter().Export(stream, sheets, configuration: configuration);

        Assert.Same(defaults, configuration.DynamicColumns);
        using var workbook = new XLWorkbook(stream);
        var contacts = workbook.Worksheet("Contacts");
        Assert.Equal("Contact", contacts.Cell("A1").GetString());
        Assert.Equal("Ada", contacts.Cell("A2").GetString());
        Assert.Equal("Id", contacts.Cell("B1").GetString());
        Assert.Equal(7, contacts.Cell("B2").GetDouble());
        Assert.Equal(32, contacts.Column(1).Width, 2);
        var owners = workbook.Worksheet("owners");
        Assert.Equal("Owner", owners.Cell("B1").GetString());
        Assert.Equal("Ada", owners.Cell("B2").GetString());
        Assert.Equal(20, owners.Column(2).Width, 2);
        Assert.Equal("Full name", workbook.Worksheet("History").Cell("B1").GetString());
        Assert.Equal("Full name", workbook.Worksheet("other").Cell("B1").GetString());
        Assert.Equal(16, workbook.Worksheet("other").Column(2).Width, 2);
        Assert.Equal("Name", workbook.Worksheet("raw").Cell("B1").GetString());
    }

    [Fact]
    public async Task ExportAsyncAppliesSheetColumnsToAsyncRows()
    {
        var rows = new[] { new Dictionary<string, object> { ["Id"] = 7, ["Name"] = "Ada" } };
        var sheets = new Dictionary<string, object> { ["people"] = rows.ToAsyncEnumerable(), ["other"] = rows };
        var configuration = new OpenXmlConfiguration
        {
            DynamicSheets =
            [
                new DynamicExcelSheetAttribute("people")
                {
                    DynamicColumns = [new DynamicExcelColumn("Name") { Name = "Contact", Index = 0 }]
                }
            ]
        };

        using var stream = new MemoryStream();
        await MiniExcelV2.Exporters.GetOpenXmlExporter().ExportAsync(stream, sheets, configuration: configuration);

        using var workbook = new XLWorkbook(stream);
        Assert.Equal("Contact", workbook.Worksheet("people").Cell("A1").GetString());
        Assert.Equal("Ada", workbook.Worksheet("people").Cell("A2").GetString());
        Assert.Equal("Name", workbook.Worksheet("other").Cell("B1").GetString());
    }

    [Fact]
    public void ExportMovesTableAndReaderValuesWithTheirIndexedHeaders()
    {
        using var table = new DataTable();
        table.Columns.Add("Id", typeof(int));
        table.Columns.Add("Name");
        table.Columns.Add("City");
        table.Rows.Add(7, "Ada", "London");
        using var reader = table.CreateDataReader();
        var sheets = new Dictionary<string, object> { ["table"] = table, ["reader"] = reader };
        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("Id") { Index = 1 }]
        };

        using var stream = new MemoryStream();
        MiniExcelV2.Exporters.GetOpenXmlExporter().Export(stream, sheets, configuration: configuration);

        using var workbook = new XLWorkbook(stream);
        foreach (var name in sheets.Keys)
        {
            var sheet = workbook.Worksheet(name);
            Assert.Equal("Name", sheet.Cell("A1").GetString());
            Assert.Equal("Ada", sheet.Cell("A2").GetString());
            Assert.Equal("Id", sheet.Cell("B1").GetString());
            Assert.Equal(7, sheet.Cell("B2").GetDouble());
            Assert.Equal("City", sheet.Cell("C1").GetString());
            Assert.Equal("London", sheet.Cell("C2").GetString());
        }
    }

    [Fact]
    public void ExportReadsSequentialReaderInSourceOrderWhenSheetColumnsAreReordered()
    {
        using var table = new DataTable();
        table.Columns.Add("Id", typeof(int));
        table.Columns.Add("Name");
        table.Rows.Add(7, "Ada");
        table.Rows.Add(8, "Grace");
        using var reader = new SequentialReader(table.CreateDataReader());
        var sheets = new Dictionary<string, object> { ["people"] = reader };
        var configuration = new OpenXmlConfiguration
        {
            DynamicSheets =
            [
                new DynamicExcelSheetAttribute("people")
                {
                    DynamicColumns = [new DynamicExcelColumn("Name") { Index = 0 }]
                }
            ]
        };

        using var stream = new MemoryStream();
        MiniExcelV2.Exporters.GetOpenXmlExporter().Export(stream, sheets, configuration: configuration);

        using var workbook = new XLWorkbook(stream);
        var sheet = workbook.Worksheet("people");
        Assert.Equal("Name", sheet.Cell("A1").GetString());
        Assert.Equal("Id", sheet.Cell("B1").GetString());
        Assert.Equal("Ada", sheet.Cell("A2").GetString());
        Assert.Equal(7, sheet.Cell("B2").GetDouble());
        Assert.Equal("Grace", sheet.Cell("A3").GetString());
        Assert.Equal(8, sheet.Cell("B3").GetDouble());
    }

    [Fact]
    public void ExportPreservesDistinctValuesForDuplicateReaderColumnNames()
    {
        using var connection = new SqliteConnection("Data Source=:memory:");
        using var reader = connection.ExecuteReader("SELECT 1 AS a, 2 AS a, 3 AS b");
        var configuration = new OpenXmlConfiguration
        {
            UseOnlyDynamicColumns = true,
            DynamicColumns = [new DynamicExcelColumn("a"), new DynamicExcelColumn("b")]
        };

        using var stream = new MemoryStream();
        MiniExcelV2.Exporters.GetOpenXmlExporter().Export(stream, reader, configuration: configuration);

        using var workbook = new XLWorkbook(stream);
        var sheet = workbook.Worksheet(1);
        Assert.Equal("a", sheet.Cell("A1").GetString());
        Assert.Equal("a", sheet.Cell("B1").GetString());
        Assert.Equal("b", sheet.Cell("C1").GetString());
        Assert.Equal(1, sheet.Cell("A2").GetDouble());
        Assert.Equal(2, sheet.Cell("B2").GetDouble());
        Assert.Equal(3, sheet.Cell("C2").GetDouble());
    }

    [Fact]
    public async Task SaveAsAsyncFiltersAndReordersReaderColumnsPerSheet()
    {
        using var table = new DataTable();
        table.Columns.Add("Id", typeof(int));
        table.Columns.Add("Name");
        table.Columns.Add("City");
        table.Rows.Add(7, "Ada", "London");
        using var people = table.CreateDataReader();
        using var cities = table.CreateDataReader();
        using var empty = table.CreateDataReader();
        var sheets = new Dictionary<string, object> { ["people"] = people, ["empty"] = empty, ["cities"] = cities };
        var configuration = new MiniExcelLibs.OpenXml.OpenXmlConfiguration
        {
            UseOnlyDynamicColumns = true,
            DynamicColumns = [new DynamicExcelColumn("City") { Name = "Location" }],
            DynamicSheets =
            [
                new MiniExcelLibs.Attributes.DynamicExcelSheetAttribute("people")
                {
                    DynamicColumns =
                    [
                        new DynamicExcelColumn("Name") { Name = "Contact", Index = 0, Width = 24 },
                        new DynamicExcelColumn("Id") { Index = 1 }
                    ]
                },
                new DynamicExcelSheetAttribute("empty") { DynamicColumns = [] }
            ]
        };

        using var stream = new MemoryStream();
        await MiniExcelLibs.MiniExcel.SaveAsAsync(stream, sheets, configuration: configuration);

        using var workbook = new XLWorkbook(stream);
        var contacts = workbook.Worksheet("people");
        Assert.Equal("Contact", contacts.Cell("A1").GetString());
        Assert.Equal("Ada", contacts.Cell("A2").GetString());
        Assert.Equal(24, contacts.Column(1).Width, 2);
        Assert.Equal(7, contacts.Cell("B2").GetDouble());
        Assert.Equal(2, contacts.ColumnsUsed().Count());
        Assert.Empty(workbook.Worksheet("empty").CellsUsed());
        Assert.Equal("Location", workbook.Worksheet("cities").Cell("A1").GetString());
        Assert.Equal("London", workbook.Worksheet("cities").Cell("A2").GetString());
        Assert.Single(workbook.Worksheet("cities").ColumnsUsed());
    }

    [Fact]
    public void SaveAsUsesTableNamesForSheetColumnsThroughV1()
    {
        using var data = new DataSet();
        foreach (var name in new[] { "people", "other" })
        {
            var table = data.Tables.Add(name);
            table.Columns.Add("Id", typeof(int));
            table.Columns.Add("Name");
            table.Rows.Add(7, "Ada");
        }
        var configuration = new MiniExcelLibs.OpenXml.OpenXmlConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("Id") { Name = "Number", Index = 1, Width = 18 }],
            DynamicSheets =
            [
                new MiniExcelLibs.Attributes.DynamicExcelSheetAttribute("people")
                {
                    DynamicColumns = [new DynamicExcelColumn("Name") { Name = "Contact", Index = 0 }]
                }
            ]
        };

        using var stream = new MemoryStream();
        MiniExcelLibs.MiniExcel.SaveAs(stream, data, configuration: configuration);

        using var workbook = new XLWorkbook(stream);
        Assert.Equal("Contact", workbook.Worksheet("people").Cell("A1").GetString());
        Assert.Equal("Ada", workbook.Worksheet("people").Cell("A2").GetString());
        var other = workbook.Worksheet("other");
        Assert.Equal("Name", other.Cell("A1").GetString());
        Assert.Equal("Number", other.Cell("B1").GetString());
        Assert.Equal(7, other.Cell("B2").GetDouble());
        Assert.Equal(18, other.Column(2).Width, 2);
    }

    private sealed class SequentialReader(IDataReader reader) : IDataReader
    {
        private int _lastOrdinal = -1;

        public bool Read()
        {
            _lastOrdinal = -1;
            return reader.Read();
        }

        public object GetValue(int i)
        {
            if (i < _lastOrdinal)
                throw new InvalidOperationException($"Cannot read ordinal {i} after {_lastOrdinal} in sequential mode.");

            _lastOrdinal = i;
            return reader.GetValue(i);
        }

        public int FieldCount => reader.FieldCount;
        public string GetName(int i) => reader.GetName(i);
        public int GetOrdinal(string name) => reader.GetOrdinal(name);
        public object this[int i] => GetValue(i);
        public object this[string name] => GetValue(GetOrdinal(name));
        public int Depth => reader.Depth;
        public bool IsClosed => reader.IsClosed;
        public int RecordsAffected => reader.RecordsAffected;
        public bool NextResult() => reader.NextResult();
        public DataTable? GetSchemaTable() => reader.GetSchemaTable();
        public void Close() => reader.Close();
        public void Dispose() => reader.Dispose();
        public int GetValues(object[] values) => reader.GetValues(values);
        public bool IsDBNull(int i) => reader.IsDBNull(i);
        public Type GetFieldType(int i) => reader.GetFieldType(i);
        public string GetDataTypeName(int i) => reader.GetDataTypeName(i);
        public IDataReader GetData(int i) => reader.GetData(i);
        public bool GetBoolean(int i) => reader.GetBoolean(i);
        public byte GetByte(int i) => reader.GetByte(i);
        public long GetBytes(int i, long offset, byte[]? buffer, int start, int length) => reader.GetBytes(i, offset, buffer, start, length);
        public char GetChar(int i) => reader.GetChar(i);
        public long GetChars(int i, long offset, char[]? buffer, int start, int length) => reader.GetChars(i, offset, buffer, start, length);
        public DateTime GetDateTime(int i) => reader.GetDateTime(i);
        public decimal GetDecimal(int i) => reader.GetDecimal(i);
        public double GetDouble(int i) => reader.GetDouble(i);
        public float GetFloat(int i) => reader.GetFloat(i);
        public Guid GetGuid(int i) => reader.GetGuid(i);
        public short GetInt16(int i) => reader.GetInt16(i);
        public int GetInt32(int i) => reader.GetInt32(i);
        public long GetInt64(int i) => reader.GetInt64(i);
        public string GetString(int i) => reader.GetString(i);
    }
}
