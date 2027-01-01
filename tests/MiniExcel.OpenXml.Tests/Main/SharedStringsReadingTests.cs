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

namespace Apache.Luovell.OpenXml.Tests.Main;

public class SharedStringsReadingTests
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private readonly OpenXmlImporter _excelImporter = MiniExcelV2.Importers.GetOpenXmlImporter();

    [Theory]
    [InlineData("<si><t>plain</t></si>", "plain")]
    [InlineData("<si><t xml:space=\"preserve\"> padded </t></si>", " padded ")]
    [InlineData("<si><t>first</t><t>second</t><t>third</t></si>", "firstsecondthird")]
    [InlineData("<si><r><t>one</t></r></si>", "one")]
    [InlineData("<si><r><rPr><b/></rPr><t xml:space=\"preserve\">one </t></r><r><t>two</t></r><r><t>three</t></r></si>", "one twothree")]
    [InlineData("<si><r><t></t></r><r><t>second</t></r></si>", "second")]
    [InlineData("<si><r><t>a</t><t>b</t></r><r/><r><t>c</t></r></si>", "abc")]
    [InlineData("<si><t>text</t><rPh sb=\"0\" eb=\"1\"><t>phonetic</t></rPh><phoneticPr fontId=\"1\"/></si>", "text")]
    [InlineData("<si/>", "")]
    [InlineData("<si></si>", "")]
    [InlineData("<si><t/></si>", "")]
    [InlineData("<si><t>_x0041__X0041_ snake_case</t></si>", "A_X0041_ snake_case")]
    public async Task Query_ReadsEveryFormOfSharedString(string item, string expected)
    {
        var sharedStrings = $"<sst xmlns=\"{Main}\"><si><t>before</t></si>{item}<si><t>after</t></si></sst>";
        object?[] expectedValues = ["before", expected, "after"];

        using var stream = CreateWorkbook(sharedStrings);
        var row = (IDictionary<string, object?>)_excelImporter.Query(stream, leaveOpen: true).Single();
        Assert.Equal(expectedValues, row.Values);

        var asyncRows = new List<IDictionary<string, object?>>();
        await foreach (IDictionary<string, object?> asyncRow in _excelImporter.QueryAsync(stream))
            asyncRows.Add(asyncRow);

        Assert.Equal(expectedValues, Assert.Single(asyncRows).Values);
    }

    [Fact]
    public void Query_IgnoresElementsFromOtherNamespaces()
    {
        const string sharedStrings = $"<x:sst xmlns:x=\"{Main}\" xmlns:o=\"urn:other\"><x:si><o:t>other</o:t><x:t>text</x:t></x:si><o:si><x:t>other</x:t></o:si><x:si><x:t>b</x:t></x:si><x:si><x:t>c</x:t></x:si></x:sst>";

        using var stream = CreateWorkbook(sharedStrings);
        var row = (IDictionary<string, object?>)_excelImporter.Query(stream).Single();

        Assert.Equal(["text", "b", "c"], row.Values);
    }

    [Fact]
    public async Task GetSheetNames_DoesNotReadSharedStrings()
    {
        using var stream = CreateWorkbook("<sst");

        Assert.Equal(["Data"], _excelImporter.GetSheetNames(stream, leaveOpen: true));
        Assert.Equal(["Data"], await _excelImporter.GetSheetNamesAsync(stream, leaveOpen: true));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task GetSheetNames_RespectsLeaveOpen(bool leaveOpen)
    {
        using var stream = CreateWorkbook($"<sst xmlns=\"{Main}\"/>");
        _excelImporter.GetSheetNames(stream, leaveOpen);
        Assert.Equal(leaveOpen, stream.CanRead);

        using var asyncStream = CreateWorkbook($"<sst xmlns=\"{Main}\"/>");
        await _excelImporter.GetSheetNamesAsync(asyncStream, leaveOpen);
        Assert.Equal(leaveOpen, asyncStream.CanRead);
    }

    [Fact]
    public async Task GetSheetNames_RejectsStreamsThatDoNotStartWithAZipHeader()
    {
        const string message = "The file is not a valid OpenXml document.";
        using var stream = CreateWorkbook($"<sst xmlns=\"{Main}\"/>", new byte[16]);

        var exception = Assert.Throws<InvalidDataException>(() => _excelImporter.GetSheetNames(stream, leaveOpen: true));
        Assert.Equal(message, exception.Message);

        exception = await Assert.ThrowsAsync<InvalidDataException>(() => _excelImporter.GetSheetNamesAsync(stream, leaveOpen: true));
        Assert.Equal(message, exception.Message);
    }

    [Fact]
    public async Task GetSheetNamesAsync_ThrowsWhenAlreadyCancelled()
    {
        using var stream = CreateWorkbook($"<sst xmlns=\"{Main}\"/>");

        await Assert.ThrowsAnyAsync<OperationCanceledException>(
            () => _excelImporter.GetSheetNamesAsync(stream, leaveOpen: true, new CancellationToken(canceled: true)));
    }

    private static MemoryStream CreateWorkbook(string sharedStrings, byte[]? prefix = null)
    {
        var stream = new MemoryStream();
        stream.Write(prefix ?? []);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            AddEntry(archive, "xl/workbook.xml", $"<workbook xmlns=\"{Main}\" xmlns:r=\"{Relationships}\"><sheets><sheet name=\"Data\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
            AddEntry(archive, "xl/_rels/workbook.xml.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{Relationships}/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>");
            AddEntry(archive, "xl/worksheets/sheet1.xml", $"<worksheet xmlns=\"{Main}\"><sheetData><row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\" t=\"s\"><v>1</v></c><c r=\"C1\" t=\"s\"><v>2</v></c></row></sheetData></worksheet>");
            AddEntry(archive, "xl/sharedStrings.xml", sharedStrings);
        }

        stream.Position = 0;
        return stream;
    }

    private static void AddEntry(ZipArchive archive, string path, string content)
    {
        using var writer = new StreamWriter(archive.CreateEntry(path).Open());
        writer.Write(content);
    }
}
