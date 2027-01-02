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

using System.Data;
using System.IO.Compression;
using System.Xml.Linq;
using Apache.Luovell.OpenXml;

namespace Apache.Luovell.Samples.MinimalApis;

internal static class SampleTemplate
{
    internal static async Task<MemoryStream> CreateAsync(OpenXmlExporter exporter)
    {
        var template = new MemoryStream();
        var sheets = new Dictionary<string, object>
        {
            ["Sheet1"] = CreateTable(),
            ["Sheet2"] = CreateTable()
        };

        await exporter.ExportAsync(template, sheets, printHeader: false);
        MergeTitleCells(template);
        template.Position = 0;
        return template;
    }

    private static DataTable CreateTable()
    {
        var table = new DataTable();
        table.Columns.Add("Column1");
        table.Columns.Add("Column2");
        table.Columns.Add("Column3");
        table.Rows.Add("{{title}}", null, null);
        table.Rows.Add("Managers", "name", "department");
        table.Rows.Add(null, "{{managers.name}}", "{{managers.department}}");
        table.Rows.Add("Employees", "name", "department");
        table.Rows.Add(null, "{{employees.name}}", "{{employees.department}}");
        return table;
    }

    private static void MergeTitleCells(MemoryStream stream)
    {
        stream.Position = 0;
        using var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true);
        foreach (var entry in archive.Entries
                     .Where(entry => entry.FullName.StartsWith(
                         "xl/worksheets/sheet",
                         StringComparison.Ordinal))
                     .Where(entry => entry.FullName.EndsWith(
                         ".xml",
                         StringComparison.Ordinal))
                     .ToArray())
        {
            XDocument document;
            using (var reader = new StreamReader(entry.Open()))
                document = XDocument.Load(reader);

            var root = document.Root!;
            var sheetData = root.Elements()
                .Single(element => element.Name.LocalName == "sheetData");
            sheetData.AddAfterSelf(
                new XElement(
                    root.Name.Namespace + "mergeCells",
                    new XAttribute("count", 1),
                    new XElement(
                        root.Name.Namespace + "mergeCell",
                        new XAttribute("ref", "A1:C1"))));

            entry.Delete();
            using var writer = new StreamWriter(
                archive.CreateEntry(entry.FullName).Open());
            writer.Write(document.ToString(SaveOptions.DisableFormatting));
        }
    }
}
