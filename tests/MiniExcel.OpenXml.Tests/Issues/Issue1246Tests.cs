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

namespace Apache.Luovell.OpenXml.Tests.Issues;

// https://github.com/apache/luovell/issues/1246
public class Issue1246Tests
{
    private readonly OpenXmlImporter _excelImporter = MiniExcelV2.Importers.GetOpenXmlImporter();

    [Fact]
    public async Task GetColumnNamesKeepsRepeatedHeaderNames()
    {
        using var stream = new MemoryStream();
        using (var workbook = new XLWorkbook())
        {
            var sheet = workbook.Worksheets.Add("Sheet1");
            string[] headers = ["id", "name", "info", "age", "info"];
            for (var i = 0; i < headers.Length; i++)
                sheet.Cell(1, i + 1).Value = headers[i];

            sheet.Cell(2, 1).Value = 1;
            sheet.Cell(2, 2).Value = "Jack";
            sheet.Cell(2, 3).Value = "a";
            sheet.Cell(2, 4).Value = 30;
            sheet.Cell(2, 5).Value = "b";
            workbook.SaveAs(stream);
        }

        stream.Position = 0;
        var expected = new[] { "id", "name", "info", "age", "info" };
        Assert.Equal(expected, _excelImporter.GetColumnNames(stream, hasHeaderRow: true, leaveOpen: true));
        stream.Position = 0;
        Assert.Equal(expected, await _excelImporter.GetColumnNamesAsync(stream, hasHeaderRow: true, leaveOpen: true));
    }
}
