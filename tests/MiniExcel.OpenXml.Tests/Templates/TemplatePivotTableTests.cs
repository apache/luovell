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
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace Apache.Luovell.OpenXml.Tests.Templates;

public class TemplatePivotTableTests
{
    private readonly OpenXmlTemplater _templater = MiniExcelV2.Templaters.GetOpenXmlTemplater();
    private static readonly object Sales = new
    {
        Sales = new[]
        {
            new { Region = "East & West", Amount = 10.5 },
            new { Region = "North", Amount = -2.0 },
            new { Region = "East & West", Amount = 4.0 }
        }
    };

    private static byte[] Template(string valueHeader = "Amount")
    {
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Sales data");
        sheet.Cell("B2").Value = "Region";
        sheet.Cell("C2").Value = valueHeader;
        sheet.Cell("B3").Value = "{{Sales.Region}}";
        sheet.Cell("C3").Value = "{{Sales.Amount}}";
        var report = book.AddWorksheet("Report");
        report.Cell("A1").Value = "Sales";
        report.Cell("A1").SetHyperlink(new XLHyperlink("https://example.org/"));
        report.Range("G4:H4").Merge();
        using var stream = new MemoryStream();
        book.SaveAs(stream);
        return stream.ToArray();
    }

    private static OpenXmlConfiguration Options(string range = "B2:C5", string cell = "D2", string? sheet = null) => new()
    {
        PivotTable = new OpenXmlPivotTable
        {
            SourceSheet = "Sales data", SourceRange = range, DestinationCell = cell, DestinationSheet = sheet
        }
    };

    [Theory]
    [InlineData(false, null)]
    [InlineData(true, "Report")]
    [InlineData(true, "New & Summary")]
    public async Task FillTemplate_CreatesLinkedPivotFromExpandedRows(bool async, string? sheet)
    {
        using var result = new MemoryStream();
        var options = Options(sheet: sheet);
        if (async)
            await _templater.FillTemplateAsync(result, Template(), Sales, options);
        else
            _templater.FillTemplate(result, Template(), Sales, options);

        result.Position = 0;
        using (var document = SpreadsheetDocument.Open(result, false))
        {
            var workbook = document.WorkbookPart!;
            var cache = Assert.Single(workbook.PivotTableCacheDefinitionParts);
            var recordPart = cache.PivotTableCacheRecordsPart!;
            var records = recordPart.PivotCacheRecords.Elements<PivotCacheRecord>().ToArray();
            Assert.Equal(3, records.Length);
            Assert.Equal(new[] { "0", "1", "0" }, records.Select(row => row.FirstChild!.GetAttribute("v", "").Value));
            Assert.Equal(new[] { "10.5", "-2", "4" }, records.Select(row => row.LastChild!.GetAttribute("v", "").Value));
            var source = cache.PivotCacheDefinition.Descendants<WorksheetSource>().Single();
            Assert.Equal("Sales data", source.Sheet!.Value);
            Assert.Equal("B2:C5", source.Reference!.Value);
            var report = workbook.WorksheetParts.Single(part => part.PivotTableParts.Any());
            var table = Assert.Single(report.PivotTableParts);
            var cells = report.Worksheet.Descendants<Cell>().ToDictionary(cell => cell.CellReference!.Value!);
            Assert.Equal("East & West", cells["D3"].InnerText);
            Assert.Equal("14.5", cells["E3"].InnerText);
            Assert.Equal("12.5", cells["E5"].InnerText);
            Assert.Equal(cache.Uri, table.PivotTableCacheDefinitionPart!.Uri);
            Assert.Equal("D2:E5", table.PivotTableDefinition.Location!.Reference!.Value);
            Assert.Equal("sum", table.PivotTableDefinition.Descendants<DataField>().Single().GetAttribute("subtotal", "").Value);
            Assert.Empty(new OpenXmlValidator().Validate(document).Select(error => $"{error.Path?.XPath} {error.Description}"));
        }

        result.Position = 0;
        using var book = new XLWorkbook(result);
        var destination = book.Worksheet(sheet ?? "Sales data");
        var pivot = Assert.Single(destination.PivotTables);
        Assert.Equal("Region", Assert.Single(pivot.RowLabels).SourceName);
        Assert.Equal(XLPivotSummary.Sum, Assert.Single(pivot.Values).SummaryFormula);
        Assert.True(book.Worksheet("Report").Cell("A1").HasHyperlink);
    }

    [Fact]
    public void FillTemplate_RejectsDuplicateHeadersAndTextAmounts()
    {
        using var result = new MemoryStream();
        Assert.Throws<ArgumentException>(() => _templater.FillTemplate(result, Template("region"), Sales, Options()));
        var invalid = new { Sales = new[] { new { Region = "East", Amount = "unknown" } } };
        Assert.Throws<ArgumentException>(() => _templater.FillTemplate(result, Template(), invalid, Options("B2:C3")));
        Assert.Equal(0, result.Length);
    }

    [Fact]
    public void FillTemplate_RejectsAnExistingPivotCache()
    {
        using var first = new MemoryStream();
        _templater.FillTemplate(first, Template(), Sales, Options());
        using var result = new MemoryStream();
        Assert.Throws<NotSupportedException>(() => _templater.FillTemplate(result, first.ToArray(), Sales, Options(cell: "J1")));
        Assert.Equal(0, result.Length);
    }

    [Theory]
    [InlineData("B2", "E1", null)]
    [InlineData("B2:C2", "E1", null)]
    [InlineData("B2:D5", "E1", null)]
    [InlineData("B2:C6", "E1", null)]
    [InlineData("B2:C5", "A1", "Invalid:Name")]
    [InlineData("B2:C5", "A1", null)]
    [InlineData("B2:C5", "A1", "Report")]
    [InlineData("B2:C5", "F1", "Report")]
    [InlineData("B2:C5", "XFD1", null)]
    [InlineData("B2:C5", "A1048574", null)]
    [InlineData("B2:C5", "A0", null)]
    public void FillTemplate_RejectsInvalidRangeOrDestination(string range, string cell, string? sheet)
    {
        using var result = new MemoryStream();
        Assert.Throws<ArgumentException>(() => _templater.FillTemplate(result, Template(), Sales, Options(range, cell, sheet)));
        Assert.Equal(0, result.Length);
    }
}
