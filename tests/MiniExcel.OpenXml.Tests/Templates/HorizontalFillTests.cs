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
using System.Xml.Linq;

namespace Apache.Luovell.OpenXml.Tests.Templates;

public class HorizontalFillTests
{
    private readonly OpenXmlTemplater _templater = MiniExcelV2.Templaters.GetOpenXmlTemplater();
    private readonly OpenXmlConfiguration _configuration = new() { HorizontalTemplateCollection = "Students" };

    private static byte[] Template(Action<IXLWorksheet> setup)
    {
        using var workbook = new XLWorkbook();
        setup(workbook.AddWorksheet("Grades"));
        using var stream = new MemoryStream();
        workbook.SaveAs(stream);
        return stream.ToArray();
    }

    [Fact]
    public void GradeSheetFillsAcrossAndMovesSummary()
    {
        var template = Template(sheet =>
        {
            sheet.Range("A1:C1").Merge().Value = "{{Title}}";
            sheet.Cell("A2").Value = "Subject";
            sheet.Cell("A3").Value = "Math";
            sheet.Cell("A4").Value = "English";
            sheet.Cell("B2").Value = "{{Students.Name}}";
            sheet.Cell("B3").Value = "{{Students.Math}}";
            sheet.Cell("B4").Value = "{{Students.English}}";
            sheet.Cell("B3").Style.Font.Bold = true;
            sheet.Column(2).Width = 18;
            sheet.Column(3).Width = 25;
            sheet.Cell("B5").Value = "$=SUM(B3:B4)";
            sheet.Cell("B6").FormulaA1 = "IF(B$3>$A$8,\"B3\",$B4)";
            sheet.Cell("C2").Value = "Average";
            sheet.Cell("C3").FormulaA1 = "AVERAGE(B3:B3)";
            sheet.Cell("C4").Value = "$=AVERAGE(B4:B4)";
            sheet.Cell("B7").Value = "Signed by {{Teacher}}";
            sheet.Cell("A8").Value = 90;
            sheet.Cell("A9").FormulaA1 = "C3+$C$4";
        });
        var students = new[]
        {
            new { Name = "Alice", Math = 95, English = 87 },
            new { Name = "Bob", Math = 80, English = 99 },
            new { Name = "Carol", Math = 92, English = 88 }
        };
        using var output = new MemoryStream();
        _templater.FillTemplate(output, template, new { Students = students, Title = "Grades", Teacher = "Lee" }, _configuration);
        output.Position = 0;
        using var workbook = new XLWorkbook(output);
        var sheet = workbook.Worksheet(1);
        Assert.Equal("Grades", sheet.Cell("A1").GetString());
        Assert.Equal("A1:E1", Assert.Single(sheet.MergedRanges).RangeAddress.ToString());
        Assert.Equal("Math", sheet.Cell("A3").GetString());
        Assert.Equal("English", sheet.Cell("A4").GetString());
        for (var i = 0; i < students.Length; i++)
        {
            Assert.Equal(students[i].Name, sheet.Cell(2, 2 + i).GetString());
            Assert.Equal(students[i].Math, sheet.Cell(3, 2 + i).GetDouble());
            Assert.Equal(students[i].English, sheet.Cell(4, 2 + i).GetDouble());
            Assert.True(sheet.Cell(3, 2 + i).Style.Font.Bold);
            Assert.Equal(18, sheet.Column(2 + i).Width, 2);
        }
        Assert.Equal(25, sheet.Column(5).Width, 2);
        Assert.Equal("SUM(D3:D4)", sheet.Cell("D5").FormulaA1);
        Assert.Equal("IF(C$3>$A$8,\"B3\",$B4)", sheet.Cell("C6").FormulaA1);
        Assert.Equal("Average", sheet.Cell("E2").GetString());
        Assert.Equal("AVERAGE(B3:D3)", sheet.Cell("E3").FormulaA1);
        Assert.Equal("AVERAGE(B4:D4)", sheet.Cell("E4").FormulaA1);
        Assert.Equal("Signed by Lee", sheet.Cell("B7").GetString());
        Assert.True(sheet.Cell("C7").IsEmpty());
        Assert.Equal("E3+$E$4", sheet.Cell("A9").FormulaA1);
        using var zip = new ZipArchive(new MemoryStream(output.ToArray()), ZipArchiveMode.Read);
        using var xml = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        var root = XDocument.Load(xml).Root!;
        Assert.Equal("A1:E9", (string?)root.Element(root.Name.Namespace + "dimension")?.Attribute("ref"));
    }

    [Fact]
    public void VerticalMergeRepeatsWithEachStudentWhileSharedTitleExpands()
    {
        var template = Template(sheet =>
        {
            sheet.Range("B1:B2").Merge();
            sheet.Cell("B1").Value = "{{Students.Name}}";
            sheet.Cell("B3").Value = "{{Students.Score}}";
            sheet.Range("A4:B4").Merge();
            sheet.Cell("A4").Value = "{{Title}}";
        });
        var students = new[] { new { Name = "Alice", Score = 95 }, new { Name = "Bob", Score = 80 } };
        using var output = new MemoryStream();
        _templater.FillTemplate(output, template, new { Students = students, Title = "Grades" }, _configuration);
        output.Position = 0;
        using var workbook = new XLWorkbook(output);
        var sheet = workbook.Worksheet(1);
        Assert.Equal(new[] { "A4:C4", "B1:B2", "C1:C2" },
            sheet.MergedRanges.Select(range => range.RangeAddress.ToString()).OrderBy(address => address));
        Assert.Equal("Alice", sheet.Cell("B1").GetString());
        Assert.Equal("Bob", sheet.Cell("C1").GetString());
        Assert.Equal(95, sheet.Cell("B3").GetDouble());
        Assert.Equal(80, sheet.Cell("C3").GetDouble());
        Assert.Equal("Grades", sheet.Cell("A4").GetString());
    }

    [Theory]
    [InlineData(0, "")]
    [InlineData(1, "Alice")]
    public async Task EmptyAndSingleCollectionsKeepTemplatePositions(int count, string expected)
    {
        var template = Template(sheet =>
        {
            sheet.Cell("B1").Value = "{{Students.Name}}";
            sheet.Cell("B1").Style.Font.Italic = true;
            sheet.Cell("C1").Value = "End";
        });
        var students = new[] { new { Name = "Alice" } }.Take(count);
        using var output = new MemoryStream();
        await _templater.FillTemplateAsync(output, template, new { Students = students }, _configuration);
        output.Position = 0;
        using var workbook = new XLWorkbook(output);
        var sheet = workbook.Worksheet(1);
        Assert.Equal(expected, sheet.Cell("B1").GetString());
        Assert.True(sheet.Cell("B1").Style.Font.Italic);
        Assert.Equal("End", sheet.Cell("C1").GetString());
    }

    [Fact]
    public void SinglePassSourceCrossesZAndKeepsSparseCells()
    {
        var template = Template(sheet =>
        {
            sheet.Cell("Z1").Value = "Student {{Students.Name}}";
            sheet.Cell("Z2").Value = "{{Students.Score}}";
            sheet.Cell("Z3").Value = "$=Z2*2+Y{{$rowindex}}";
            sheet.Cell("AC4").Value = "End";
        });
        var passes = 0;
        IEnumerable<object> Students()
        {
            passes++;
            yield return new { Name = "A", Score = 9 };
            yield return new { Name = "B", Score = 8 };
        }
        using var output = new MemoryStream();
        _templater.FillTemplate(output, template, new { Students = Students() }, _configuration);
        Assert.Equal(1, passes);
        output.Position = 0;
        using var workbook = new XLWorkbook(output);
        var sheet = workbook.Worksheet(1);
        Assert.Equal("Student B", sheet.Cell("AA1").GetString());
        Assert.Equal(8, sheet.Cell("AA2").GetDouble());
        Assert.Equal("AA2*2+Z3", sheet.Cell("AA3").FormulaA1);
        Assert.Equal("End", sheet.Cell("AD4").GetString());
    }

    [Fact]
    public async Task SinglePassSourceIsSharedAcrossWorksheets()
    {
        var template = Template(sheet =>
        {
            sheet.Name = "Math";
            sheet.Cell("B1").Value = "{{Students.Name}}";
            sheet.Workbook.AddWorksheet("English").Cell("B1").Value = "{{Students.Name}}";
        });
        var passes = 0;
        IEnumerable<object> Students()
        {
            if (++passes > 1)
                yield break;
            yield return new { Name = "Alice" };
            yield return new { Name = "Bob" };
        }

        using var output = new MemoryStream();
        await _templater.FillTemplateAsync(output, template, new { Students = Students() }, _configuration);
        output.Position = 0;
        using var workbook = new XLWorkbook(output);
        foreach (var name in new[] { "Math", "English" })
        {
            var sheet = workbook.Worksheet(name);
            Assert.Equal("Alice", sheet.Cell("B1").GetString());
            Assert.Equal("Bob", sheet.Cell("C1").GetString());
        }
        Assert.Equal(1, passes);
    }

    [Fact]
    public void ParametrizedSheetUsesItsOwnHorizontalSource()
    {
        var template = Template(sheet =>
        {
            sheet.Cell("B1").Value = "{{Students}}";
            sheet.Workbook.AddWorksheet("$Classes$").Cell("B1").Value = "{{Students}}";
        });
        var input = new
        {
            Students = new[] { "Alice", "Bob" },
            Classes = new[] { new { Students = new[] { "Carol" } } }
        };
        using var output = new MemoryStream();
        _templater.FillTemplate(output, template, input, _configuration);
        output.Position = 0;
        using var workbook = new XLWorkbook(output);
        Assert.Equal("Bob", workbook.Worksheet(1).Cell("C1").GetString());
        Assert.Equal("Carol", workbook.Worksheet(2).Cell("B1").GetString());
        Assert.True(workbook.Worksheet(2).Cell("C1").IsEmpty());
    }

    [Fact]
    public void ReusedSourceStillChecksEachWorksheetsColumnLimit()
    {
        var template = Template(sheet =>
        {
            sheet.Cell("B1").Value = "{{Students}}";
            sheet.Workbook.AddWorksheet("Wide").Cell("XFD1").Value = "{{Students}}";
        });
        using var output = new MemoryStream();
        var error = Assert.Throws<InvalidDataException>(() =>
            _templater.FillTemplate(output, template, new { Students = new[] { "Alice", "Bob" } }, _configuration));
        Assert.Contains("column limit", error.Message);
    }

    [Fact]
    public async Task OtherCollectionsStillFillDownOnTheSameSheet()
    {
        var template = Template(sheet =>
        {
            sheet.Cell("B1").Value = "{{Students}}";
            sheet.Cell("A2").Value = "{{Subjects.Name}}";
            sheet.Cell("C3").Value = "End";
        });
        var value = new
        {
            Students = new[] { "Alice", "Bob" },
            Subjects = new[] { new { Name = "Math" }, new { Name = "English" } }
        };
        using var output = new MemoryStream();
        await _templater.FillTemplateAsync(output, template, value, _configuration);
        output.Position = 0;
        using var workbook = new XLWorkbook(output);
        var sheet = workbook.Worksheet(1);
        Assert.Equal("Alice", sheet.Cell("B1").GetString());
        Assert.Equal("Bob", sheet.Cell("C1").GetString());
        Assert.Equal("Math", sheet.Cell("A2").GetString());
        Assert.Equal("English", sheet.Cell("A3").GetString());
        Assert.Equal("End", sheet.Cell("D4").GetString());
    }

    [Theory]
    [InlineData("C2", "{{Students.Name}}", "one column")]
    [InlineData("XFD2", "End", "column limit")]
    public void RejectsAmbiguousOrOversizedExpansions(string address, string value, string reason)
    {
        var template = Template(sheet =>
        {
            sheet.Cell("B1").Value = "{{Students.Name}}";
            sheet.Cell(address).Value = value;
        });
        var students = new[] { new { Name = "A" }, new { Name = "B" } };
        using var output = new MemoryStream();
        var error = Assert.Throws<InvalidDataException>(() =>
            _templater.FillTemplate(output, template, new { Students = students }, _configuration));
        Assert.Contains(reason, error.Message);
    }

    [Fact]
    public void DefaultIsVertical()
    {
        var template = Template(sheet => sheet.Cell("A1").Value = "{{Students.Name}}");
        var students = new[] { new { Name = "A" }, new { Name = "B" } };
        using var output = new MemoryStream();
        _templater.FillTemplate(output, template, new { Students = students });
        output.Position = 0;
        using var workbook = new XLWorkbook(output);
        var sheet = workbook.Worksheet(1);
        Assert.Equal("A", sheet.Cell("A1").GetString());
        Assert.Equal("B", sheet.Cell("A2").GetString());
        Assert.True(sheet.Cell("B1").IsEmpty());
    }
}
