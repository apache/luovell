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

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace Apache.Luovell.Tests.Word;

public class MiniWordIssue1433Tests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task RepeatedRowsStayAtTemplatePosition(bool inContentControl)
    {
        var row = Row("{{Items.Name}}");
        OpenXmlElement target = inContentControl ? new SdtRow(new SdtContentRow(row)) : row;
        var template = WordTemplate.Create(new Table(
            new TableProperties(), new TableGrid(new GridColumn()), Row("Before"), target, Row("After")));
        var data = new { Items = new[] { new { Name = "One" }, new { Name = "Two" } } };

        using var output = new MemoryStream(await WordTemplate.Render(template, data, useAsync: false));
        using var result = WordprocessingDocument.Open(output, false);
        Assert.Empty(new OpenXmlValidator().Validate(result));
        var rows = result.MainDocumentPart!.Document.Descendants<TableRow>().ToArray();
        Assert.Equal(new[] { "Before", "One", "Two", "After" }, rows.Select(row => row.InnerText));
        if (inContentControl)
        {
            Assert.IsType<SdtContentRow>(rows[1].Parent);
            Assert.Same(rows[1].Parent, rows[2].Parent);
        }
    }

    private static TableRow Row(string value) => new(new TableCell(WordTemplate.Paragraph(value)));
}
