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
using Apache.Luovell.OpenXml.FluentMapping;
using Apache.Luovell.Tests.Common.Utils;

namespace Apache.Luovell.OpenXml.Tests.Issues;

// https://github.com/apache/luovell/issues/1748
public class Issue1748Tests
{
    private readonly OpenXmlImporter _importer = MiniExcelV2.Importers.GetOpenXmlImporter();
    private readonly OpenXmlExporter _exporter = MiniExcelV2.Exporters.GetOpenXmlExporter();
    private readonly OpenXmlTemplater _templater = MiniExcelV2.Templaters.GetOpenXmlTemplater();

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task ExportToLongerStreamReplacesTrailingContent(bool useAsync, bool fastMode)
    {
        using var file = AutoDeletingPath.Create();
        _exporter.Export(file.FilePath, Enumerable.Range(1, 40).Select(i => new { Id = i, Name = $"old {i}" }));
        var values = Enumerable.Range(1, 20).Select(i => new { Id = i, Name = "new" }).ToArray();
        var configuration = new OpenXmlConfiguration { FastMode = fastMode };

        using (var stream = fastMode ? File.Open(file.FilePath, FileMode.Open, FileAccess.ReadWrite) : File.OpenWrite(file.FilePath))
        {
            if (useAsync)
                await _exporter.ExportAsync(stream, values, configuration: configuration);
            else
                _exporter.Export(stream, values, configuration: configuration);

            Assert.Equal(stream.Length, stream.Position);
        }

        var rows = _importer.Query(file.FilePath, hasHeaderRow: true).ToList();
        Assert.Equal(20, rows.Count);
        Assert.Equal("new", rows[0].Name);
        Assert.Equal("new", rows[^1].Name);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task FillTemplateToLongerStreamReplacesTrailingContent(bool useAsync)
    {
        using var file = AutoDeletingPath.Create();
        _exporter.Export(file.FilePath, Enumerable.Range(1, 5000).Select(i => new { Id = i, Name = $"old {i}" }));
        var value = new { Name = "Jack", CreateDate = new DateTime(2021, 1, 1), VIP = true, Points = 123 };
        var templatePath = PathHelper.GetFile("xlsx/TestTemplateEasyFill.xlsx");

        using (var stream = File.OpenWrite(file.FilePath))
        {
            if (useAsync)
                await _templater.FillTemplateAsync(stream, templatePath, value);
            else
                _templater.FillTemplate(stream, templatePath, value);

            Assert.Equal(stream.Length, stream.Position);
        }

        var rows = _importer.Query(file.FilePath).ToList();
        Assert.Equal("Jack", rows[1].A);
        Assert.Equal("Jack has 123 points", rows[1].E);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task MergeSameCellsToLongerStreamReplacesTrailingContent(bool useAsync)
    {
        using var source = AutoDeletingPath.Create();
        using (var sourceWorkbook = new XLWorkbook())
        {
            var sheet = sourceWorkbook.AddWorksheet("Sheet1");
            sheet.Cell("A1").Value = "Id";
            sheet.Cell("B1").Value = "Name";
            sheet.Cell("A2").Value = 1;
            sheet.Cell("B2").Value = "new";
            sourceWorkbook.SaveAs(source.FilePath);
        }
        var sourceBytes = File.ReadAllBytes(source.FilePath);
        using var output = new NonClosingMemoryStream();
        _exporter.Export(output, Enumerable.Range(1, 5000).Select(i => new { Id = i, Name = $"old {i}" }));
        var oldLength = output.Length;
        output.Position = 0;

        if (useAsync)
            await _templater.MergeSameCellsAsync(output, sourceBytes);
        else
            _templater.MergeSameCells(output, sourceBytes);

        Assert.True(output.Length < oldLength);
        Assert.Equal(output.Length, output.Position);
        output.Position = 0;
        using var workbook = new XLWorkbook(output);
        Assert.Equal("new", workbook.Worksheet(1).Cell("B2").GetString());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task MergeSameCellsInPlaceOnReadWriteFileStream(bool useAsync)
    {
        using var file = AutoDeletingPath.Create();
        using (var workbook = new XLWorkbook())
        {
            var sheet = workbook.AddWorksheet("Sheet1");
            string[] values = ["@merge", "North", "North", "South", "South", "@endmerge"];
            for (var i = 0; i < values.Length; i++)
                sheet.Cell(i + 1, 1).Value = values[i];
            workbook.SaveAs(file.FilePath);
        }

        using (var stream = new FileStream(file.FilePath, FileMode.Open, FileAccess.ReadWrite))
        {
            if (useAsync)
                await _templater.MergeSameCellsAsync(stream, file.FilePath);
            else
                _templater.MergeSameCells(stream, file.FilePath);
        }

        Assert.True(new FileInfo(file.FilePath).Length > 0);
        using var result = new XLWorkbook(file.FilePath);
        var worksheet = result.Worksheet(1);
        Assert.Equal("North", worksheet.Cell("A1").GetString());
        Assert.Equal(
            ["A1:A2", "A3:A4"],
            worksheet.MergedRanges.Select(range => range.RangeAddress.ToString()).OrderBy(range => range));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task CopyAndAddSheetToLongerStreamReplacesTrailingContent(bool useAsync)
    {
        using var input = new MemoryStream();
        _exporter.Export(input, new[] { new { Id = 1, Name = "new" } });
        using var output = new MemoryStream();
        _exporter.Export(output, Enumerable.Range(1, 5000).Select(i => new { Id = i, Name = $"old {i}" }));
        input.Position = 0;
        output.Position = 0;
        var values = new[] { new { Note = "added" } };

        if (useAsync)
            await _exporter.CopyAndAddSheetAsync(input, output, values, sheetName: "Notes");
        else
            _exporter.CopyAndAddSheet(input, output, values, sheetName: "Notes");

        Assert.Equal(output.Length, output.Position);
        output.Position = 0;
        using var workbook = new XLWorkbook(output);
        Assert.Equal(["Sheet1", "Notes"], workbook.Worksheets.Select(s => s.Name).ToArray());
        Assert.Equal("new", workbook.Worksheet("Sheet1").Cell("B2").GetString());
        Assert.Equal("added", workbook.Worksheet("Notes").Cell("A2").GetString());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task MappingExporterToLongerStreamReplacesTrailingContent(bool useAsync)
    {
        var registry = new MappingRegistry();
        registry.Configure<MappedRow>(configuration =>
        {
            configuration.Property(row => row.Id).ToCell("A1");
            configuration.Property(row => row.Name).ToCell("B1");
        });
        using var stream = new MemoryStream();
        _exporter.Export(stream, Enumerable.Range(1, 5000).Select(i => new { Id = i, Name = $"old {i}" }));
        stream.Position = 0;
        var exporter = MiniExcelV2.Exporters.GetMappingExporter(registry);
        var rows = new[] { new MappedRow { Id = 1, Name = "new" } };

        if (useAsync)
            await exporter.ExportAsync(stream, rows);
        else
            exporter.Export(stream, rows);

        Assert.Equal(stream.Length, stream.Position);
        stream.Position = 0;
        var imported = new List<MappedRow>();
        await foreach (var row in MiniExcelV2.Importers.GetMappingImporter(registry).QueryAsync<MappedRow>(stream))
            imported.Add(row);

        var result = Assert.Single(imported);
        Assert.Equal("new", result.Name);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task MappingTemplaterToLongerStreamReplacesTrailingContent(bool useAsync)
    {
        using var template = new MemoryStream();
        _exporter.Export(template, new[]
        {
            new { A = "Name", B = "Points" },
            new { A = "", B = "" }
        });
        var templateBytes = template.ToArray();
        var registry = new MappingRegistry();
        registry.Configure<MappedTemplateRow>(configuration =>
        {
            configuration.Property(row => row.Name).ToCell("A3");
            configuration.Property(row => row.Points).ToCell("B3");
        });
        using var output = new MemoryStream();
        _exporter.Export(output, Enumerable.Range(1, 5000).Select(i => new { A = i, B = $"old {i}" }));
        output.Position = 0;
        var templater = MiniExcelV2.Templaters.GetMappingTemplater(registry);
        var rows = new[] { new MappedTemplateRow { Name = "new", Points = 123 } };

        if (useAsync)
        {
            using var templateStream = new MemoryStream(templateBytes);
            await templater.FillTemplateAsync(output, templateStream, rows);
        }
        else
        {
            templater.FillTemplate(output, templateBytes, rows);
        }

        Assert.Equal(output.Length, output.Position);
        output.Position = 0;
        using var workbook = new XLWorkbook(output);
        Assert.Equal("new", workbook.Worksheet(1).Cell("A3").GetString());
        Assert.Equal("123", workbook.Worksheet(1).Cell("B3").GetString());
    }

    private sealed class NonClosingMemoryStream : MemoryStream
    {
        protected override void Dispose(bool disposing) { }
        public override ValueTask DisposeAsync() => default;
    }

    private sealed class MappedRow
    {
        public int Id { get; set; }
        public string Name { get; set; } = "";
    }

    private sealed class MappedTemplateRow
    {
        public string Name { get; set; } = "";
        public int Points { get; set; }
    }
}
