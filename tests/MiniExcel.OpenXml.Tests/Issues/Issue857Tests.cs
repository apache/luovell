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

using System.Xml.Linq;
using ClosedXML.Excel;

namespace Apache.Luovell.OpenXml.Tests.Issues;

public class Issue857Tests
{
    [Theory]
    [InlineData(1, 1, "A5:B7", "A5:B6")]
    [InlineData(3, 1, "A7:B9", "A7:B8")]
    [InlineData(1, 4, "A5:B10", "A5:B9")]
    [InlineData(3, 4, "A7:B12", "A7:B11")]
    public async Task TableAndFilterFollowRowsAboveAndInsideTheTable(int before, int inside, string tableRef, string filterRef)
    {
        using var template = new MemoryStream();
        using (var book = new XLWorkbook())
        {
            var sheet = book.AddWorksheet("Data");
            sheet.Cell("A1").Value = "{{intro.Name}}";
            sheet.Cell("A5").Value = "Name";
            sheet.Cell("B5").Value = "Age";
            sheet.Cell("A6").Value = "{{children.Name}}";
            sheet.Cell("B6").Value = "{{children.Age}}";
            var table = sheet.Range("A5:B6").CreateTable("Children");
            table.ShowTotalsRow = true;
            table.Field("Name").TotalsRowLabel = "Total";
            var other = book.AddWorksheet("Other");
            other.Cell("A1").Value = "Code";
            other.Cell("A2").Value = "ABC";
            other.Range("A1:A2").CreateTable("Codes").ShowAutoFilter = false;
            book.SaveAs(template);
        }

        var data = new
        {
            intro = Enumerable.Range(1, before).Select(i => new { Name = $"Title{i}" }).ToList(),
            children = Enumerable.Range(1, inside).Select(i => new { Name = $"Child{i}", Age = i }).ToList()
        };
        using var output = new MemoryStream();
        await MiniExcelV2.Templaters.GetOpenXmlTemplater().FillTemplateAsync(output, template, data);

        using var archive = new ZipArchive(output, ZipArchiveMode.Read);
        var tables = archive.Entries.Where(e => e.FullName.StartsWith("xl/tables/")).Select(entry =>
        {
            using var stream = entry.Open();
            return XDocument.Load(stream).Root!;
        }).ToDictionary(t => t.Attribute("name")!.Value);
        var root = tables["Children"];
        Assert.Equal(tableRef, (string?)root.Attribute("ref"));
        Assert.Equal(filterRef, (string?)root.Element(root.Name.Namespace + "autoFilter")?.Attribute("ref"));
        Assert.Equal("Total", (string?)root.Descendants(root.Name.Namespace + "tableColumn").First().Attribute("totalsRowLabel"));
        Assert.Equal("A1:A2", (string?)tables["Codes"].Attribute("ref"));
        Assert.Null(tables["Codes"].Element(root.Name.Namespace + "autoFilter"));
    }
}
