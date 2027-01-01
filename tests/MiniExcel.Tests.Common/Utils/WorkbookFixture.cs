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
using System.Text.RegularExpressions;

namespace Apache.Luovell.Tests.Common.Utils;

public static class WorkbookFixture
{
    public static string CreateSingleCellDimension()
    {
        var path = CreatePath();
        using (var workbook = new XLWorkbook())
        {
            workbook.AddWorksheet().Cell("C2").Value = "B";
            workbook.SaveAs(path);
        }
        RewriteWorksheet(path, xml => xml.Replace("ref=\"A1:C2\"", "ref=\"C2\""));
        return path;
    }

    public static string CreateWithoutCellReferences()
    {
        var path = CreatePath();
        using (var workbook = new XLWorkbook())
        {
            var sheet = workbook.AddWorksheet("mySheet");
            sheet.Cell("A1").Value = 1;
            sheet.Cell("A2").Value = 1;
            sheet.Cell("B2").Value = "\"<>+}{\\nHello World";
            sheet.Cell("C2").Value = true;
            sheet.Cell("D2").Value = "2021-03-16T19:10:21";
            sheet.Cell("E2").Value = 1;
            workbook.SaveAs(path);
        }
        RewriteWorksheet(path, xml => Regex.Replace(xml, " r=\"[A-Z]+[0-9]+\"", ""));
        return path;
    }

    private static string CreatePath() =>
        Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid():N}.xlsx");

    private static void RewriteWorksheet(string path, Func<string, string> rewrite)
    {
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        var entry = archive.GetEntry("xl/worksheets/sheet1.xml")!;
        using var reader = new StreamReader(entry.Open());
        var xml = reader.ReadToEnd();
        reader.Dispose();
        entry.Delete();
        using var writer = new StreamWriter(archive.CreateEntry(entry.FullName).Open());
        writer.Write(rewrite(xml));
    }
}
