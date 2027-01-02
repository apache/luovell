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

namespace Apache.Luovell.Csv.Tests.Issues;

/// <summary>
/// https://github.com/apache/luovell/issues/1254
/// Columns with a blank header but content below it should not stop the named
/// columns from being read; they are skipped, as in the OpenXml reader.
/// </summary>
public class Issue1254Tests
{
    private readonly CsvImporter _csvImporter = MiniExcelV2.Importers.GetCsvImporter();

    [Theory]
    [InlineData("Id,,Name\r\n1,extra,Jack\r\n2,more,Lisa\r\n")]
    [InlineData("Id, ,Name\r\n1,extra,Jack\r\n2,more,Lisa\r\n")]
    [InlineData("Id,,,Name\r\n1,extra,more,Jack\r\n2,x,y,Lisa\r\n")]
    public async Task QuerySkipsColumnsWithBlankHeaders(string csv)
    {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(csv));

        var rows = _csvImporter.Query(stream, hasHeaderRow: true, leaveOpen: true)
            .Cast<IDictionary<string, object?>>().ToList();
        AssertRows(rows);

        var asyncRows = new List<IDictionary<string, object?>>();
        await foreach (var row in _csvImporter.QueryAsync(stream, hasHeaderRow: true, leaveOpen: true))
            asyncRows.Add(row);
        AssertRows(asyncRows);
    }

    [Fact]
    public void QueryStillRejectsRowShorterThanHeader()
    {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes("Id,,Name\r\n1,extra\r\n"));

        Assert.Throws<ColumnNotFoundException>(() =>
            _csvImporter.Query(stream, hasHeaderRow: true, leaveOpen: true).ToList());
    }

    [Fact]
    public void QueryFillsMissingNamedColumnWhenConfigured()
    {
        var config = new CsvConfiguration { FillMissingColumns = true };
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes("Id,,Name\r\n1,extra\r\n"));

        var row = (IDictionary<string, object?>)_csvImporter
            .Query(stream, hasHeaderRow: true, configuration: config, leaveOpen: true).Single();

        Assert.Equal("1", row["Id"]);
        Assert.Null(row["Name"]);
        Assert.Equal(2, row.Count);
    }

    private static void AssertRows(List<IDictionary<string, object?>> rows)
    {
        Assert.Equal(2, rows.Count);
        Assert.Equal(["Id", "Name"], rows[0].Keys);
        Assert.Equal("1", rows[0]["Id"]);
        Assert.Equal("Jack", rows[0]["Name"]);
        Assert.Equal("2", rows[1]["Id"]);
        Assert.Equal("Lisa", rows[1]["Name"]);
    }
}
