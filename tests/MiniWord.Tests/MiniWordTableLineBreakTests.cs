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

using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace Apache.Luovell.Tests.Word;

public class MiniWordTableLineBreakTests
{
    [Theory]
    [InlineData("line1\r\nline2\r\nline3", "line1\nline2\nline3", false)]
    [InlineData("line1\nline2\nline3", "line1\nline2\nline3", false)]
    [InlineData("line1\rline2\rline3", "line1\nline2\nline3", false)]
    [InlineData("line1\rline2\rline3", "line1\nline2\nline3", true)]
    [InlineData("\r\nline1\n\nline2\r\n", "\nline1\n\nline2\n", false)]
    public async Task TableCellKeepsEachLineBreakInPlace(string value, string expected, bool useAsync)
    {
        var run = new Run(new Text("{{Items.Description}}"), new Break(), new Text("footer"));
        var row = new TableRow(new TableCell(new Paragraph(run)));
        var template = WordTemplate.Create(new Table(new TableProperties(), new TableGrid(new GridColumn()), row));
        var data = new { Items = new[] { new { Description = value } } };

        using var output = new MemoryStream(await WordTemplate.Render(template, data, useAsync));
        using var result = WordprocessingDocument.Open(output, false);
        Assert.Empty(new OpenXmlValidator().Validate(result));
        var cell = Assert.Single(result.MainDocumentPart!.Document!.Descendants<TableCell>());
        var paragraph = Assert.Single(cell.Elements<Paragraph>());
        var content = paragraph.Descendants<Run>().SelectMany(r => r.ChildElements);
        Assert.Equal(expected + "\nfooter", string.Concat(content.Select(node => node is Break ? "\n" : node.InnerText)));
        Assert.Equal(expected.Count(c => c == '\n') + 1, paragraph.Descendants<Break>().Count());
    }
}
