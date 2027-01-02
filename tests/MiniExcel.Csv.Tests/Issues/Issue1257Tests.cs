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

// https://github.com/apache/luovell/issues/1257
public class Issue1257Tests
{
    private readonly CsvExporter _csvExporter = MiniExcelV2.Exporters.GetCsvExporter();

    private static List<UserAccount> CreateAccounts() =>
    [
        new() { Id = "1", Name = "Jack" },
        new() { Id = "2", Name = "Lisa" }
    ];

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task AppendToEmptyStreamWritesHeaderRow(bool useAsync)
    {
        using var stream = new MemoryStream();

        if (useAsync)
            await _csvExporter.AppendAsync(stream, CreateAccounts());
        else
            _csvExporter.Append(stream, CreateAccounts());

        Assert.Equal("Id,Name\r\n1,Jack\r\n2,Lisa\r\n", Encoding.UTF8.GetString(stream.ToArray()).TrimStart('\uFEFF'));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task AppendToNonEmptyStreamDoesNotRepeatHeaderRow(bool useAsync)
    {
        using var stream = new MemoryStream();
        await stream.WriteAsync(Encoding.UTF8.GetBytes("Id,Name\r\n0,Existing\r\n"));

        if (useAsync)
            await _csvExporter.AppendAsync(stream, CreateAccounts());
        else
            _csvExporter.Append(stream, CreateAccounts());

        Assert.Equal("Id,Name\r\n0,Existing\r\n1,Jack\r\n2,Lisa\r\n", Encoding.UTF8.GetString(stream.ToArray()).TrimStart('\uFEFF'));
    }

    [Fact]
    public async Task AppendToEmptyStreamWithPrintHeaderFalseWritesNoHeaderRow()
    {
        using var stream = new MemoryStream();

        await _csvExporter.AppendAsync(stream, CreateAccounts(), printHeader: false);

        Assert.Equal("1,Jack\r\n2,Lisa\r\n", Encoding.UTF8.GetString(stream.ToArray()).TrimStart('\uFEFF'));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task AppendToExistingEmptyFileWritesHeaderRow(bool useAsync)
    {
        using var path = AutoDeletingPath.Create(FileType.Csv);
        await File.WriteAllTextAsync(path.FilePath, string.Empty);

        if (useAsync)
            await _csvExporter.AppendAsync(path.FilePath, CreateAccounts());
        else
            _csvExporter.Append(path.FilePath, CreateAccounts());

        Assert.Equal("Id,Name\r\n1,Jack\r\n2,Lisa\r\n", await File.ReadAllTextAsync(path.FilePath));
    }

    private class UserAccount
    {
        public string Id { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
    }
}
