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

namespace Apache.Luovell.OpenXml.Tests.Issues;

public class Issue1731Tests
{
    private readonly OpenXmlImporter _excelImporter = MiniExcelV2.Importers.GetOpenXmlImporter();
    private readonly OpenXmlExporter _excelExporter = MiniExcelV2.Exporters.GetOpenXmlExporter();

    [Theory]
    [InlineData("plain")]
    [InlineData("a_b")]
    [InlineData("_x0041_x0042_")]
    [InlineData("<a href=\"x\">'&'</a>")]
    [InlineData("line\r\nbreak\ttab")]
    [InlineData("\u0001control")]
    [InlineData("emoji \U0001F600 and \u6F22\u5B57")]
    [InlineData(" padded ")]
    public async Task ExportedTextIsReadBackUnchanged(string text)
    {
        var values = new[] { new { Text = text, Number = 1.5 }, new { Text = "short", Number = 2.5 } };

        using var stream = new MemoryStream();
        _excelExporter.Export(stream, values);
        using var asyncStream = new MemoryStream();
        await _excelExporter.ExportAsync(asyncStream, values);

        foreach (var output in new[] { stream, asyncStream })
        {
            output.Position = 0;
            var rows = _excelImporter.Query(output, true).Cast<IDictionary<string, object?>>().ToList();
            Assert.Equal([text, "short"], rows.Select(row => row["Text"]));
            Assert.Equal([1.5, 2.5], rows.Select(row => row["Number"]));
        }
    }

    [Fact]
    public void WritingACellDoesNotAllocateACopyOfItsText()
    {
        const int length = 1000;
        var text = new string('a', length);
        var small = Enumerable.Repeat(new { Text = text }, 100).ToList();
        var large = Enumerable.Repeat(new { Text = text }, 1100).ToList();

        var bytesPerCell = (MeasureAllocatedBytes(() => Write(large)) - MeasureAllocatedBytes(() => Write(small))) / 1000;

        Assert.InRange(bytesPerCell, 0, length * sizeof(char));
    }

    private void Write(object values) => _excelExporter.Export(Stream.Null, values);

    private static long MeasureAllocatedBytes(Action action)
    {
        action();
        var before = GC.GetAllocatedBytesForCurrentThread();
        action();
        return GC.GetAllocatedBytesForCurrentThread() - before;
    }
}
