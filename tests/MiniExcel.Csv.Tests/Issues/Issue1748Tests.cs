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

// https://github.com/apache/luovell/issues/1748
public class Issue1748Tests
{
    private readonly CsvExporter _csvExporter = MiniExcelV2.Exporters.GetCsvExporter();

    // The default writer closes the stream, so keep it open to inspect the bytes after the export
    private static readonly CsvConfiguration LeaveOpenConfig = new()
    {
        StreamWriterFunc = stream => new StreamWriter(stream, new UTF8Encoding(false), 1024, leaveOpen: true)
    };

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ExportToLongerStreamReplacesExistingRows(bool useAsync)
    {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes("Id,Name\r\n1,old\r\n2,old\r\n3,old\r\n4,old\r\n"));
        var values = new[] { new { Id = 1, Name = "new" } };

        if (useAsync)
            await _csvExporter.ExportAsync(stream, values, configuration: LeaveOpenConfig);
        else
            _csvExporter.Export(stream, values, configuration: LeaveOpenConfig);

        Assert.Equal("Id,Name\r\n1,new\r\n", Encoding.UTF8.GetString(stream.ToArray()));
    }
}
