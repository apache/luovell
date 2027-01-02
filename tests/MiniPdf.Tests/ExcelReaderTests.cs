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

using System.IO.Compression;
using Xunit;

namespace Apache.Luovell.Tests.Pdf;

public class ExcelReaderTests
{
    [Theory]
    [InlineData(false, "B1")]
    [InlineData(true, "B1")]
    [InlineData(false, null)]
    [InlineData(true, null)]
    public void UnstyledCellsInheritTheFillOfTheirOwnColumn(bool lowMemory, string? secondCellReference)
    {
        using Stream workbook = new MemoryStream();
        using (var archive = new ZipArchive(workbook, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteEntry(archive, "xl/styles.xml", """
                <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <fills>
                    <fill><patternFill patternType="none"/></fill>
                    <fill><patternFill patternType="gray125"/></fill>
                    <fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill>
                  </fills>
                  <cellXfs><xf fillId="0"/><xf fillId="2"/></cellXfs>
                </styleSheet>
                """);
            var reference = secondCellReference is null ? "" : $" r=\"{secondCellReference}\"";
            WriteEntry(archive, "xl/worksheets/sheet1.xml", $"""
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <cols><col min="1" max="1" style="1"/></cols>
                  <sheetData>
                    <row r="1"><c r="A1"><v>1</v></c><c{reference}><v>2</v></c><c r="C1"><v>3</v></c></row>
                  </sheetData>
                </worksheet>
                """);
        }
        workbook.Position = 0;

        using var storage = lowMemory ? new LowMemoryWorkbook() : null;
        storage?.Prepare(workbook);
        var sheets = ExcelReader.ReadSheets(storage?.Package ?? workbook, lowMemory: storage);

        var row = Assert.Single(Assert.Single(sheets).Rows);
        Assert.Equal(new PdfColor?[] { PdfColor.Red, null, null }, row.Select(cell => cell.FillColor));
    }

    private static void WriteEntry(ZipArchive archive, string path, string xml)
    {
        using var writer = new StreamWriter(archive.CreateEntry(path).Open());
        writer.Write(xml);
    }
}
