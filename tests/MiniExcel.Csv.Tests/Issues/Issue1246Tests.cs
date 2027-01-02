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

// https://github.com/apache/luovell/issues/1246
public class Issue1246Tests
{
    private readonly CsvImporter _csvImporter = MiniExcelV2.Importers.GetCsvImporter();

    [Theory]
    [InlineData("id,name,info,age,info\r\n1,Jack,a,30,b\r\n")]
    [InlineData("id,name,info,age,info\r\n")]
    public async Task GetColumnNamesKeepsRepeatedHeaderNames(string csv)
    {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(csv));

        var expected = new[] { "id", "name", "info", "age", "info" };
        Assert.Equal(expected, _csvImporter.GetColumnNames(stream, hasHeaderRow: true, leaveOpen: true));
        Assert.Equal(expected, await _csvImporter.GetColumnNamesAsync(stream, hasHeaderRow: true, leaveOpen: true));
    }
}
