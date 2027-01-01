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
using System.IO.Compression;

namespace Apache.Luovell.Tests.Common.Utils;

public static class TableFixture
{
    public static string Create()
    {
        var path = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid():N}.xlsx");
        using var workbook = new XLWorkbook();

        var sheet = workbook.AddWorksheet("Sheet1");
        sheet.Cell("A1").Value = "Col1";
        sheet.Cell("B1").Value = "Col2";
        sheet.Cell("C1").Value = "Col3";
        sheet.Cell("A2").Value = "aaa";
        sheet.Cell("B2").Value = 123;
        sheet.Cell("C2").Value = new DateTime(2026, 5, 17);
        sheet.Cell("A3").Value = "bbb";
        sheet.Cell("B3").Value = 456;
        sheet.Cell("C3").Value = new DateTime(2026, 5, 18);
        sheet.Cell("A4").Value = "ccc";
        sheet.Cell("B4").Value = 789;
        sheet.Cell("C4").Value = new DateTime(2026, 5, 19);
        sheet.Range("A1:C4").CreateTable("Table1");

        sheet.Cell("E1").Value = "Prop1";
        sheet.Cell("F1").Value = "Prop2";
        sheet.Cell("G1").Value = "Prop3";
        sheet.Cell("H1").Value = "Prop4";
        sheet.Cell("E2").Value = "test";
        sheet.Cell("F2").Value = 11;
        sheet.Cell("G2").Value = "aaa";
        sheet.Cell("H2").Value = new TimeSpan(10, 30, 0);
        sheet.Cell("E3").Value = "other";
        sheet.Cell("F3").Value = 22;
        sheet.Cell("G3").Value = "bbb";
        sheet.Cell("H3").Value = new TimeSpan(11, 45, 0);
        sheet.Range("E1:H3").CreateTable("Table2");

        var customSheet = workbook.AddWorksheet("CustomSheet");
        customSheet.Cell("A1").Value = "Name";
        customSheet.Cell("B1").Value = "Value";
        customSheet.Cell("A2").Value = "custom";
        customSheet.Cell("B2").Value = 1;
        customSheet.Range("A1:B2").CreateTable("CustomTable");

        workbook.SaveAs(path);
        using (var archive = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            foreach (var entry in archive.Entries
                .Where(entry => entry.FullName.StartsWith("xl/tables/", StringComparison.Ordinal))
                .ToArray())
            {
                using var reader = new StreamReader(entry.Open());
                var xml = reader.ReadToEnd();
                reader.Dispose();
                entry.Delete();

                var normalized = archive.CreateEntry(entry.FullName);
                using var writer = new StreamWriter(normalized.Open());
                writer.Write(xml
                    .Replace("x:table", "table")
                    .Replace("x:autoFilter", "autoFilter")
                    .Replace("x:tableColumns", "tableColumns")
                    .Replace("x:tableColumn", "tableColumn")
                    .Replace("x:tableStyleInfo", "tableStyleInfo")
                    .Replace("xmlns:x=", "xmlns="));
            }
        }
        return path;
    }
}

public sealed class FilePathCleanup(string path) : IDisposable
{
    public void Dispose()
    {
        if (File.Exists(path))
            File.Delete(path);
    }
}
