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
using System.Xml.Linq;

namespace Apache.Luovell.Tests.Common.Utils;

public static class WorkbookFixture
{
    public static string Get(string name)
    {
        if (TemplateFixture.Supports(name))
            return TemplateFixture.Get(name);

        return GeneratedFixturePath.GetOrCreate(
            name,
            path => Create(Path.GetFileName(name), path));
    }

    private static void Create(string name, string path)
    {
        switch (name)
        {
            case "TestChess.xlsx":
                CreateWorkbook(path, FillChess);
                break;
            case "Issue527Template.xlsx":
                CreateWorkbook(path, (IXLWorksheet sheet) =>
                {
                    SetRow(sheet, 1, "Name", "UserType");
                    SetRow(sheet, 2, "{{t.Name}}", "{{t.UserType}}");
                });
                break;
            case "Issue888_DataWithFrame.xlsx":
                CreateWorkbook(path, (IXLWorksheet sheet) =>
                {
                    SetRow(sheet, 2, "Key", "Value");
                    SetRow(sheet, 3, "Key1", "Value1");
                    SetRow(sheet, 4, "Key2", "Value2");
                });
                break;
            case "NotDuplicateSharedStrings_10x100.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    for (var column = 1; column <= 10; column++)
                        sheet.Cell(1, column).Value = $"Key{column}";
                    for (var row = 2; row <= 101; row++)
                    for (var column = 1; column <= 10; column++)
                        sheet.Cell(row, column).Value = $"Key{column}Value{row - 1}";
                });
                ConvertInlineStringsToSharedStrings(path, duplicateEntries: true);
                break;
            case "Test10000x10.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    for (var row = 1; row <= 10_000; row++)
                    for (var column = 1; column <= 10; column++)
                        sheet.Cell(row, column).Value = "synthetic-value";
                });
                break;
            case "Test5x2.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    for (var row = 1; row <= 5; row++)
                        SetRow(sheet, row, $"A{row}", $"B{row}");
                });
                break;
            case "TestBasicTemplate.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 1, "ID", "Name", "Age", "InDate", "VIP", "Points");
                    SetRow(sheet, 2, "{{Users.ID}}", "{{Users.Name}}", "{{Users.Age}}", "{{Users.InDate}}", "{{Users.VIP}}", "{{Users.Points}}");
                });
                break;
            case "TestCenterEmptyRow.xlsx":
                CreateWorkbook(path, FillCenterEmptyRow);
                break;
            case "TestCustomExcelColumnAttribute.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    var values = new[] { "Test1", "Test2", "Test3", "Test4", "Test5", "Test6", "Column1", "Column2", "Test7" };
                    SetRow(sheet, 1, values);
                    SetRow(sheet, 2, values);
                });
                break;
            case "TestDateOnlyMapping.xlsx":
                CreateWorkbook(path, workbook =>
                {
                    var sheet = workbook.AddWorksheet("Worksheet");
                    SetRow(sheet, 1, "Date", "DateWithFormat");
                    for (var index = 0; index < 100; index++)
                    {
                        var date = index switch
                        {
                            0 => "27/09/2020",
                            1 => "25/10/2020",
                            2 => "10/04/2021",
                            7 => "01/06/2020",
                            _ => "01/01/2000"
                        };
                        var formattedDate = date.Split('/').Select((part, partIndex) =>
                            partIndex == 2 ? part : part.TrimStart('0')).Aggregate((left, right) => $"{left}.{right}");
                        SetRow(sheet, index + 2, date, formattedDate);
                    }
                });
                break;
            case "TestDatetimeSpanFormat_ClosedXml.xlsx":
                CreateWorkbook(path, workbook =>
                {
                    var sheet = workbook.AddWorksheet("Sample Sheet");
                    sheet.Cell("A1").Value = new DateTime(2021, 3, 20, 23, 39, 42, 313);
                    sheet.Cell("B1").Value = TimeSpan.FromHours(10);
                });
                break;
            case "TestDynamicQueryBasic_WithoutHead.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 1, "MiniExcel", 1);
                    SetRow(sheet, 2, "Github", 2);
                });
                break;
            case "TestDynamicQueryBasic.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 1, "Column1", "Column2");
                    SetRow(sheet, 2, "MiniExcel", 1);
                    SetRow(sheet, 3, "Github", 2);
                });
                break;
            case "TestDynamicSheet.xlsx":
                CreateWorkbook(path, workbook =>
                {
                    var users = workbook.AddWorksheet("Users");
                    SetRow(users, 1, "Name", "Age");
                    SetRow(users, 2, "Jack", 25);
                    SetRow(users, 3, "Mike", 44);
                    var departments = workbook.AddWorksheet("Departments");
                    SetRow(departments, 1, "ID", "Name");
                    SetRow(departments, 2, "01", "HR");
                    SetRow(departments, 3, "02", "IT");
                });
                break;
            case "TestEmpty.xlsx":
                CreateWorkbook(path, (IXLWorksheet sheet) => sheet.Cell("A1").Clear());
                break;
            case "TestEmptySelfClosingRow.xlsx":
                CreateWorkbook(path, FillEmptySelfClosingRows);
                EnsureSelfClosingRows(path);
                break;
            case "TestIEnumerableType.xlsx":
                CreateWorkbook(path, FillEnumerableTemplate);
                break;
            case "TestImageType.xlsx":
                CreateWorkbook(path, FillImageTemplate);
                break;
            case "TestIssue122.xlsx":
                CreateWorkbook(path, FillMergedDepartments);
                EnsureEmptyCells(path, "A3", "A4", "A6", "A7");
                break;
            case "TestIssue122_2.xlsx":
                CreateWorkbook(path, FillMergedGrid);
                EnsureEmptyCells(
                    path,
                    "A3", "A4", "B2", "B3", "B4", "A6", "A7", "B5", "B6", "B7",
                    "C3", "D2", "D3", "D4", "D5", "D6", "D7", "E2", "E3", "E4", "E5", "E6", "E7");
                break;
            case "TestIssue137.xlsx":
                CreateWorkbook(path, FillIssue137);
                break;
            case "TestIssue138.xlsx":
                CreateWorkbook(path, FillIssue138);
                break;
            case "TestIssue142.xlsx":
                CreateWorkbook(path, FillIssue142);
                break;
            case "TestIssue147.xlsx":
                CreateWorkbook(path, FillIssue147);
                break;
            case "TestIssue149.xlsx":
                CreateWorkbook(path, FillControlCharacters);
                RestoreControlCharacterEscapes(path);
                break;
            case "TestIssue153.xlsx":
                CreateWorkbook(path, FillIssue153);
                break;
            case "TestIssue157.xlsx":
                CreateWorkbook(path, FillIssue157);
                break;
            case "TestIssue1732.xlsx":
                CreateWorkbook(path, FillIssue1732);
                break;
            case "TestIssue186_Template.xlsx":
                CreateWorkbook(path, FillIssue186);
                break;
            case "TestIssue20250403_SaveAsByTemplate_OPT.xlsx":
                CreateWorkbook(path, FillIssue20250403);
                break;
            case "TestIssue207_2.xlsx":
                CreateWorkbook(path, FillIssue207);
                break;
            case "TestIssue208.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    sheet.Cell(1, 16_384).Value = "synthetic-end";
                });
                break;
            case "TestIssue220.xlsx":
                CreateWorkbook(path, FillIssue220);
                break;
            case "TestIssue222.xlsx":
                CreateWorkbook(path, FillIssue222);
                break;
            case "TestIssue226.xlsx":
                CreateWorkbook(path, workbook =>
                {
                    var sheet = workbook.AddWorksheet("Sheet1");
                    sheet.Cell("A2").Value = "{{employees.name}}";
                    workbook.AddWorksheet("Sheet2");
                    workbook.AddWorksheet("Sheet3");
                });
                break;
            case "TestIssue229.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    for (var column = 1; column <= 54; column++)
                        sheet.Cell(1, column).Value = column <= 10 ? $"Column{column}" : $"Synthetic{column}";
                    SetRow(sheet, 2, "CC2", "CC2", "SIE", "A1", null, "-", "-", "-", "-", "-");
                    SetRow(sheet, 3, "CC2", "CC2", "SIE", "A2");
                    SetRow(sheet, 4, "CC2", "CC2", "SIE", "A3");
                });
                EnsureEmptyRows(path, 5);
                break;
            case "TestIssue233.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 1, "Size");
                    SetRow(sheet, 2, 0.55);
                    SetRow(sheet, 3, "0.55/1.1");
                });
                break;
            case "TestIssue24020201.xlsx":
                CreateWorkbook(path, (IXLWorksheet sheet) =>
                {
                    sheet.Cell("A2").Value = "{{list2.col1}}";
                    sheet.Cell("B3").Value = "{{B.col1}}";
                });
                break;
            case "TestIssue256.xlsx":
                CreateWorkbook(path, FillIssue256);
                break;
            case "TestIssue292.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 1, "Name", "Age", "Name", "Age");
                    SetRow(sheet, 2, "Jack", 22, "Mike", 25);
                    SetRow(sheet, 3, "Henry", 44, "Jerry", 44);
                });
                break;
            case "TestIssue309.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 1, "ID", "Name", "SEQ", "Rem");
                    SetRow(sheet, 2, 1, "AA", 3);
                    SetRow(sheet, 3, 2, "BB", 4);
                    SetRow(sheet, 4, 3, "CC", "Error");
                });
                break;
            case "TestIssue409.xlsx":
                CreateWorkbook(path, FillIssue409);
                break;
            case "TestIssue413.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 1, "id", "time");
                    SetRow(sheet, 2, "{{list.id}}", "{{list.time}}");
                });
                break;
            case "TestIssue542.xlsx":
                CreateWorkbook(path, FillIssue542);
                break;
            case "TestIssue553.xlsx":
                CreateWorkbook(path, FillIssue553);
                break;
            case "TestIssue585.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 1, "Col1", "Col2", "Col3");
                    SetRow(sheet, 2, "Bar", null, "1");
                    SetRow(sheet, 3, "Foo", null, "1");
                });
                break;
            case "TestIssue606_Template.xlsx":
                CreateWorkbook(path, FillIssue606);
                break;
            case "TestIssue686.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 1, "name", "id");
                    for (var row = 1; row <= 10; row++)
                        SetRow(sheet, row + 1, $"test-{row - 1}", row - 1);
                });
                break;
            case "TestIssue697.xlsx":
                CreateWorkbook(path, FillIssue697);
                break;
            case "TestIssue763.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    for (var row = 1; row <= 13; row++)
                    for (var column = 1; column <= 8; column++)
                        sheet.Cell(row, column).Value = $"{(char)('A' + column - 1)}{row}";
                });
                break;
            case "TestIssue768.xlsx":
                CreateWorkbook(path, FillIssue768);
                break;
            case "TestIssue771.xlsx":
                CreateWorkbook(path, FillIssue771);
                break;
            case "TestIssue773_Template.xlsx":
                CreateWorkbook(path, FillIssue773);
                break;
            case "TestIssue809.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 2, "Test1", "Test2");
                    SetRow(sheet, 3, 1, 2);
                });
                break;
            case "DateTimeMidnight.xlsx":
                CreateDateTimeFixture(path, new DateTime(2025, 1, 1));
                break;
            case "DateTimeNotMidnight.xlsx":
                CreateDateTimeFixture(path, new DateTime(2025, 1, 1, 1, 0, 0));
                break;
            case "TestIssue881.xlsx":
                CreateWorkbook(path, workbook =>
                {
                    var sheet = workbook.AddWorksheet("test");
                    SetRow(sheet, 1, "Units", "Quantity");
                    SetRow(sheet, 2, "ton", "NaN");
                    SetRow(sheet, 3, "ton", "Not-valid");
                });
                break;
            case "TestIssue915.xlsx":
                CreateWorkbook(path, workbook =>
                {
                    var sheet = workbook.AddWorksheet("Foglio1");
                    SetRow(sheet, 1, "Name", "Altitude");
                    SetRow(sheet, 2, "{{Data.Name}}", "{{Data.Altitude}}");
                });
                break;
            case "TestIssueI3X2ZL_datetime_error.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 3, null, "Col1", "Col2");
                    SetRow(sheet, 4, null, 1, new DateTime(2021, 5, 4));
                    SetRow(sheet, 5, null, 2, new DateTime(2021, 5, 5));
                    SetRow(sheet, 6, null, 3, "error");
                    SetRow(sheet, 7, null, 4, new DateTime(2021, 5, 6));
                });
                break;
            case "TestIssueI3X2ZL_int_error.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 1, "Col1", "Col2");
                    SetRow(sheet, 2, 1, new DateTime(2021, 5, 4));
                    SetRow(sheet, 3, "error", new DateTime(2021, 5, 5));
                    SetRow(sheet, 4, 3, "error");
                    SetRow(sheet, 5, 4, new DateTime(2021, 5, 6));
                });
                break;
            case "TestIssueI40QA5_1.xlsx":
                CreateWorkbook(path, sheet => FillEmployeeNumbers(sheet, "EmpNo"));
                break;
            case "TestIssueI40QA5_2.xlsx":
                CreateWorkbook(path, sheet => FillEmployeeNumbers(sheet, "No"));
                break;
            case "TestIssueI40QA5_3.xlsx":
                CreateWorkbook(path, sheet => FillEmployeeNumbers(sheet, "EmployeeNo"));
                break;
            case "TestIssueI40QA5_4.xlsx":
                CreateWorkbook(path, sheet => FillEmployeeNumbers(sheet, "X"));
                break;
            case "TestIssueI4DQUN.xlsx":
                CreateWorkbook(path, (IXLWorksheet sheet) =>
                {
                    sheet.Cell("B2").Value = "{{Title}}";
                    sheet.Cell("A3").Value = "&1";
                    sheet.Cell("B4").Value = "{{Details.Value}}";
                });
                break;
            case "TestIssueI4HL54_Template.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 1, "Text");
                    SetRow(sheet, 2, "{{Texts.Text}}");
                });
                break;
            case "TestIssueI4WM67.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 1, "ID", "Name");
                    SetRow(sheet, 2, "{{users.ID}}", "{{users.Name}}");
                });
                break;
            case "TestIssueI4WXFB.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 1, "Name", "{{Name}}");
                    SetRow(sheet, 2, "Amount", "{{Amount}}");
                    SetRow(sheet, 3, "Company", "{{Company}}");
                });
                break;
            case "TestIssueI4YCLQ_2.xlsx":
                CreateWorkbook(path, FillIssueI4YCLQ);
                break;
            case "TestITemplateTypeAutoMapping.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 1, "string", "int", "decimal", "double", "datetime", "bool", "Guid");
                    SetRow(sheet, 2, "{{string}}", "{{int}}", "{{decimal}}", "{{double}}", "{{datetime}}", "{{bool}}", "{{Guid}}");
                });
                break;
            case "TestMergeWithLimitTag.xlsx":
                CreateWorkbook(path, FillMergeLimitTemplate);
                break;
            case "TestMergeWithTag.xlsx":
                CreateWorkbook(path, FillMergeTemplate);
                EnsureEmptyCells(
                    path, "B2", "B3", "B4", "B5", "B6", "B7", "B8", "B9", "B10", "B11", "B12");
                break;
            case "TestMultiSheet.xlsx":
                CreateWorkbook(path, FillMultiSheet);
                break;
            case "TestNoDimension.xlsx":
                CreateWorkbook(path, workbook =>
                {
                    var sheet = workbook.AddWorksheet("Worksheet");
                    FillUserAccountHeaders(sheet, includeIgnored: false, useTypedDates: false);
                    FillUserAccounts(sheet, 101, includeIgnored: false, useTypedDates: false);
                });
                RemoveDimension(path);
                EnsureEmptyCells(path, "H1");
                break;
            case "TestParametrizedSheet.xlsx":
                CreateWorkbook(path, FillParametrizedSheet);
                break;
            case "TestQueryRange.xlsx":
                CreateWorkbook(path, FillQueryRange);
                break;
            case "TestsIssue255_Template.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 1, "Time", "Time2");
                    SetRow(sheet, 2, "{{Issue255DTO.Time}}", "{{Issue255DTO.Time2}}");
                    sheet.Cell("A2").Style.NumberFormat.Format = "yyyy";
                    sheet.Cell("B2").Style.NumberFormat.Format = "yyyy";
                });
                break;
            case "TestTemplateBasicIEmumerableFillConditional.xlsx":
                CreateWorkbook(path, FillConditionalTemplate);
                EnsureEmptyCells(path, "B8");
                SetWorksheetDimension(path, "A1:B8");
                break;
            case "TestTemplateBasicIEmumerableFillGroup.xlsx":
                CreateWorkbook(path, FillGroupTemplate);
                EnsureEmptyCells(path, "B8");
                SetWorksheetDimension(path, "A1:B8");
                break;
            case "TestTemplateCenterEmpty.xlsx":
                CreateWorkbook(path, FillCenterEmptyTemplate);
                EnsureEmptyRows(path, Enumerable.Range(9, 12).ToArray());
                SetWorksheetDimension(path, "A1:C20");
                break;
            case "TestTemplateComplex.xlsx":
                CreateWorkbook(path, workbook => FillComplexTemplate(workbook, prefixed: false));
                EnsureEmptyCells(path, "A3", "A5");
                break;
            case "TestTemplateComplexWithNamespacePrefix.xlsx":
                CreateWorkbook(path, workbook => FillComplexTemplate(workbook, prefixed: true));
                PrefixWorksheetXml(path);
                break;
            case "TestTemplateEasyFill.xlsx":
                CreateWorkbook(path, sheet =>
                {
                    SetRow(sheet, 1, "Name", "CreateDate", "VIP", "Points", "REM");
                    SetRow(sheet, 2, "{{Name}}", "{{CreateDate}}", "{{VIP}}", "{{Points}}", "{{Name}} has {{Points}} points");
                });
                break;
            case "TestTemplateGithubProjects.xlsx":
                CreateWorkbook(path, FillGithubProjectsTemplate);
                break;
            case "TestTrimColumnNames.xlsx":
                CreateWorkbook(path, workbook =>
                {
                    var sheet = workbook.AddWorksheet("Foglio1");
                    SetRow(sheet, 1, "\nName", "Age                                             ", "              \n               Mail", "                        Points");
                    FillTrimmedRows(sheet);
                });
                break;
            case "TestTypeMapping_AutoCheckFormat.xlsx":
                CreateWorkbook(path, FillAutoCheckFormat);
                break;
            case "TestTypeMapping.xlsx":
                CreateWorkbook(path, workbook =>
                {
                    var sheet = workbook.AddWorksheet("Worksheet");
                    FillUserAccountHeaders(sheet, includeIgnored: true, useTypedDates: true);
                    FillUserAccounts(sheet, 100, includeIgnored: true, useTypedDates: true);
                });
                break;
            case "TestUriMapping.xlsx":
                CreateWorkbook(path, workbook =>
                {
                    var sheet = workbook.AddWorksheet("Worksheet");
                    SetRow(sheet, 1, "Name", "Age", "Url");
                    SetRow(sheet, 2, "Account-001", 20, "https://example.test/account-001");
                    SetRow(sheet, 3, "Account-002", 21, "https://example.test/account-002");
                });
                EnsureEmptyRows(path, Enumerable.Range(4, 98).ToArray());
                SetWorksheetDimension(path, "A1:C101");
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(name), name, "No generated XLSX fixture is registered.");
        }
    }

    private static void CreateWorkbook(string path, Action<IXLWorksheet> fill)
    {
        using var workbook = new XLWorkbook();
        fill(workbook.AddWorksheet("Sheet1"));
        workbook.SaveAs(path);
    }

    private static void CreateWorkbook(string path, Action<XLWorkbook> fill)
    {
        using var workbook = new XLWorkbook();
        fill(workbook);
        workbook.SaveAs(path);
    }

    private static void SetRow(IXLWorksheet sheet, int row, params object?[] values)
    {
        for (var column = 0; column < values.Length; column++)
        {
            if (values[column] is not null)
                sheet.Cell(row, column + 1).Value = XLCellValue.FromObject(values[column]!);
        }
    }

    private static void FillChess(IXLWorksheet sheet)
    {
        SetRow(sheet, 1, "col1", null, "col2", null, "col3");
        SetRow(sheet, 2, null, 1, null, 1, null, 1);
        SetRow(sheet, 3, 1, null, 1, null, 1);
        SetRow(sheet, 4, null, 1, null, 1, null, 1);
    }

    private static void FillCenterEmptyRow(IXLWorksheet sheet)
    {
        SetRow(sheet, 1, "a", "b", "c", "d");
        SetRow(sheet, 2, 1, null, 3);
        SetRow(sheet, 3, null, 2, null, 4);
        SetRow(sheet, 5, 1, null, 3);
        SetRow(sheet, 6, null, 2, null, 4);
    }

    private static void FillEmptySelfClosingRows(IXLWorksheet sheet)
    {
        SetRow(sheet, 1, null, 1, 1);
        SetRow(sheet, 2, 1, 1);
        SetRow(sheet, 4, 2);
        SetRow(sheet, 10, 1);
        sheet.Range("A3:XFD3").Merge();
    }

    private static void FillEnumerableTemplate(IXLWorksheet sheet)
    {
        SetRow(sheet, 1, "string", "int", "decimal", "double", "datetime", "bool", "Guid");
        SetRow(sheet, 2, "{{Ts.string}}", "{{Ts.int}}", "{{Ts.decimal}}", "{{Ts.double}}", "{{Ts.datetime}}", "{{Ts.bool}}", "{{Ts.Guid}}");
    }

    private static void FillImageTemplate(XLWorkbook workbook)
    {
        var first = workbook.AddWorksheet("Sheet1");
        SetRow(first, 1, "{{title}}");
        first.Range("A1:C1").Merge();
        SetRow(first, 2, "Managers", null, "department");
        SetRow(first, 3, null, null, "{{managers.department}}", " ");
        SetRow(first, 4, "Employees", "name", "department");
        SetRow(first, 5, null, "{{employees.name}}", "{{employees.department}}");

        var second = workbook.AddWorksheet("Sheet2");
        SetRow(second, 1, "{{title}}");
        second.Range("A1:C1").Merge();
        SetRow(second, 2, "Managers", "name", "department");
        SetRow(second, 3, null, "{{managers.name}}", "{{managers.department}}");
        SetRow(second, 4, "Employees", "name", "department");
        SetRow(second, 5, null, "{{employees.name}}", "{{employees.department}}");
    }

    private static void FillMergedDepartments(IXLWorksheet sheet)
    {
        SetRow(sheet, 1, "Department", "Name");
        SetRow(sheet, 2, "HR", "Jack");
        SetRow(sheet, 3, null, "Henry");
        SetRow(sheet, 4, null, "Terry");
        SetRow(sheet, 5, "IT", "Mike");
        SetRow(sheet, 6, null, "John");
        SetRow(sheet, 7, null, "Peter");
        sheet.Range("A2:A4").Merge();
        sheet.Range("A5:A7").Merge();
    }

    private static void FillMergedGrid(IXLWorksheet sheet)
    {
        SetRow(sheet, 1, "Test1", "Test2", "Test3", "Test4", "Test5");
        SetRow(sheet, 2, "V1", null, "V3");
        SetRow(sheet, 4, null, null, "V4");
        SetRow(sheet, 5, "V2", null, "V5");
        SetRow(sheet, 6, null, null, "V6");
        sheet.Range("A2:B4").Merge();
        sheet.Range("A5:B7").Merge();
        sheet.Range("C2:E3").Merge();
        sheet.Range("C4:E4").Merge();
        sheet.Range("C5:E5").Merge();
        sheet.Range("C6:E7").Merge();
    }

    private static void FillIssue137(IXLWorksheet sheet)
    {
        SetRow(sheet, 1, "比例", "商品", "滿倉口數", " ", " ", " ", 0, "1為港幣 0為台幣");
        for (var row = 2; row <= 11; row++)
            SetRow(sheet, row, 1 - ((row - 2) * 0.05), "MTX", 10);
    }

    private static void FillIssue138(IXLWorksheet sheet)
    {
        SetRow(sheet, 1, "Date", "實單每日損益", "程式每日損益", "商品", "滿倉口數", "波段", "當沖");
        foreach (var row in new[] { 2, 4, 7 })
            SetRow(sheet, row, new DateTime(2021, 3, 1), 1, 2, "測試商品1", 111.11, 111.11, 111.11);
    }

    private static void FillIssue142(IXLWorksheet sheet)
    {
        SetRow(sheet, 1, "MyProperty100", null, "MyProperty102", null, "CustomColumnName", null, "MyProperty103", "MyProperty6", "MyProperty2");
        SetRow(sheet, 2, "MyProperty100", null, "MyProperty102", null, "CustomColumnName", null, "MyProperty103", "MyProperty6", "MyProperty2");
    }

    private static void FillIssue147(XLWorkbook workbook)
    {
        var first = workbook.AddWorksheet("Sheet1");
        var second = workbook.AddWorksheet("Sheet2");
        foreach (var sheet in new[] { first, second })
        {
            SetRow(sheet, 2, "A2", "B2", "C2", "D2", "E2");
            SetRow(sheet, 3, "A3", "B3", "Column1", "Column2", "Column3");
            SetRow(sheet, 4, null, "B4", "C4", "D4", "E4");
            SetRow(sheet, 5, null, "B5", "C5", "D5", "E5");
            SetRow(sheet, 6, null, "B6", "C6", "D6", "E6");
            SetRow(sheet, 7, null, "B7");
            SetRow(sheet, 9, null, null, "C9", "D9", "E9");
            SetRow(sheet, 12, null, "B12", "C12", "D12", "E12");
            SetRow(sheet, 13, null, "B13", "C13", "D13", "E13");
        }
        SetRow(second, 1, "A1", "B1", "C1", "D1", "E1");
    }

    private static void FillControlCharacters(IXLWorksheet sheet)
    {
        sheet.Name = "Sample Sheet";
        var characters = Enumerable.Range(0, 32).Concat([127]);
        var row = 1;
        foreach (var value in characters)
        {
            var text = value switch
            {
                0 or 1 or 2 or 3 or 4 or 5 or 6 or 7 or 8 => $"_x{value:x4}_",
                9 => "\t",
                11 => "_x000B_",
                12 => "_x000C_",
                _ => $"_x{value:x4}_"
            };
            sheet.Cell(row++, 1).Value = text;
        }
    }

    private static void FillIssue153(IXLWorksheet sheet)
    {
        SetRow(
            sheet,
            1,
            "序号", "代号", "新代号", "名称", "XXX", "部门名称", "单位", "ERP工时   (小时)A",
            "工时(秒) A/3600", "标准人工工时(秒)", "生产标准机器工时(秒)", "财务、标准机器工时(秒)",
            "更新日期", "产品机种", "备注", "最近一次修改前的标准工时(秒)", "最近一次修改前的标准机时(秒)", "备注1");
        SetRow(sheet, 2, 1, "synthetic-code");
    }

    private static void FillIssue157(IXLWorksheet sheet)
    {
        FillUserAccountHeaders(sheet, includeIgnored: false, useTypedDates: true);
        FillUserAccounts(sheet, 5, includeIgnored: false, useTypedDates: true);
    }

    private static void FillIssue1732(XLWorkbook workbook)
    {
        AddSheet(workbook, "EndGroupBelowOneRow", "Report", "@endgroup");
        AddSheet(workbook, "EndGroupBelowTwoRows", "A", "B", "@endgroup");
        AddSheet(workbook, "GroupWithoutRows", "@group", "@endgroup", "End");
        AddSheet(workbook, "SecondEndGroup", "@group", "{{items.Name}}", "@endgroup", "@endgroup");
        AddSheet(workbook, "EndGroupBeforeGroup", "@endgroup", "@group", "{{items.Name}}", "@endgroup");
        AddSheet(workbook, "EndGroupOnFirstRow", "@endgroup", "Start", "End");
        AddSheet(workbook, "RowAfterEndGroup", "Start", "Middle", "@endgroup", "End");
        AddSheet(workbook, "RowAfterSecondEndGroup", "@group", "{{items.Name}}", "@endgroup", "@endgroup", "End");
        AddSheet(workbook, "GroupWithoutRowsBelow", "Start", "@group", "@endgroup", "End");
        AddSheet(workbook, "ValueBelowOneRow", "Report", "{{title}}");
        AddSheet(workbook, "ValueBetweenRows", "Start", "Middle", "{{title}}", "End");
        AddSheet(workbook, "NestedGroups", "@group", "@group", "{{items.Name}}", "@endgroup", "@endgroup", "End");
        AddSheet(workbook, "EmptyGroupBeforeGroup", "@group", "@endgroup", "@group", "{{items.Name}}", "@endgroup", "End");
        AddSheet(workbook, "EmptyGroupAfterGroup", "@group", "{{items.Name}}", "@endgroup", "@group", "@endgroup", "End");
    }

    private static void AddSheet(XLWorkbook workbook, string name, params string[] values)
    {
        var sheet = workbook.AddWorksheet(name);
        for (var row = 0; row < values.Length; row++)
            sheet.Cell(row + 1, 1).Value = values[row];
    }

    private static void FillIssue186(IXLWorksheet sheet)
    {
        sheet.Name = "Demo";
        sheet.Cell("B3").Value = "Image1:";
        sheet.Cell("B9").Value = "Image2:";
    }

    private static void FillIssue20250403(IXLWorksheet sheet)
    {
        SetRow(sheet, 1, "value1", "value2");
        SetRow(sheet, 2, "{{list.value1}}", "{{list.value2}}");
        sheet.Range("B1:C1").Merge();
        sheet.Range("B2:C2").Merge();
    }

    private static void FillIssue207(IXLWorksheet sheet)
    {
        SetRow(sheet, 1, "{{project.name}}", "{{project.content}}");
        SetRow(sheet, 3, "Test1", "Test2", "Test3");
        SetRow(sheet, 7, "{{project.name}}", "{{project.content}}");
        foreach (var range in new[] { "A1:A2", "B1:B2", "A3:A6", "B3:B5", "C3:C4" })
            sheet.Range(range).Merge();
    }

    private static void FillIssue220(IXLWorksheet sheet)
    {
        SetRow(sheet, 1, "PRT_ID", "Apr", "May", "Jun");
        SetRow(sheet, 2, "001N", 16, null, 90);
        SetRow(sheet, 3, "001N", null, null, 91843.25 - 90);
        SetRow(sheet, 4, "002N", 1000, null, 50000.99);
        SetRow(sheet, 5, "002N");
        SetRow(sheet, 6, "003N", 1, 2, 3);
        SetRow(sheet, 7, "003N", null, 4);
        SetRow(sheet, 8, "004N", 5, 6);
        SetRow(sheet, 9, "004N", null, null, 7);
        SetRow(sheet, 10, "004N", 8, 9);
    }

    private static void FillIssue222(IXLWorksheet sheet)
    {
        sheet.Name = "1";
        SetRow(sheet, 1, "订单创建时间", "订单付款时间");
        for (var row = 2; row <= 3; row++)
        {
            SetRow(sheet, row, 44315, 44315);
            sheet.Range(row, 1, row, 2).Style.NumberFormat.Format = "yyyy-MM-dd";
        }
    }

    private static void FillIssue256(XLWorkbook workbook)
    {
        var sheet = workbook.AddWorksheet("Sheet1");
        SetRow(sheet, 1, "日期", "下次日");
        for (var row = 2; row <= 10; row++)
        {
            SetRow(
                sheet,
                row,
                row == 2 ? new DateTime(2003, 4, 16) : new DateTime(2020, 1, row),
                row == 2 ? new DateTime(2004, 4, 16) : new DateTime(2021, 1, row));
        }
        workbook.AddWorksheet("Sheet2");
        workbook.AddWorksheet("Sheet3");
    }

    private static void FillIssue409(XLWorkbook workbook)
    {
        var sheet = workbook.AddWorksheet("test");
        SetRow(sheet, 1, "Units", "Quantity");
        SetRow(sheet, 2, "ton", 0.002886);
        SetRow(sheet, 3, "ton", "4,1E-05");
        SetRow(sheet, 4, "ton", 0.02586);
        SetRow(sheet, 5, "ton", 0.000217);
        SetRow(sheet, 6, "m", 17.4024812);
        SetRow(sheet, 7, "ton", "1,43E-06");
        SetRow(sheet, 8, "ton", "9,9E-06");
    }

    private static void FillIssue542(IXLWorksheet sheet)
    {
        sheet.Name = "Foglio1";
        for (var row = 1; row <= 16; row++)
            SetRow(
                sheet,
                row,
                $"10000000-0000-4000-8000-{row:D12}",
                $"Account-{row:D3}");
    }

    private static void FillIssue553(XLWorkbook workbook)
    {
        var sheet = workbook.AddWorksheet("Sheet1");
        SetRow(sheet, 1, "ITM", " Material NO  ", null, "Material Name", "Material Specifications", "Unit", "Qty", "Unit Price", "Amount", "ESD ", null, null, "Reference", null);
        SetRow(sheet, 3, "{{B.ITM}}", "=PRD_NOW", null, "=PRD_NM_C", "=IC_PRD_SPC", "=PRD_UINT");
        SetRow(sheet, 4, null, null, null, null, null, null, null, " Summary：");
        SetRow(sheet, 5, "Synthetic purchase-order note.");
        foreach (var range in new[] { "A5:N11", "B1:C1", "B3:C3", "B4:C4", "M1:N1", "M3:N3" })
            sheet.Range(range).Merge();
        workbook.AddWorksheet("Sheet2");
        workbook.AddWorksheet("Sheet3");
    }

    private static void FillIssue606(IXLWorksheet sheet)
    {
        sheet.Name = "Реестр договоров";
        SetRow(sheet, 1, "{{Title}}");
        sheet.Range("A1:R1").Merge();
        SetRow(sheet, 2, "{{Period}}");
        sheet.Range("A2:R2").Merge();
        var headers = new[] { "№", "Стандарт", "Регион", "Дилер", "Торговая точка", "Наименование клиента", "Тип документа", "Серия и номер", "Дата рождения", "Тарифный план", "Phone", "Sim", "Contract", "Created", "Description", "User", "Payment", "State" };
        SetRow(sheet, 3, headers);
        SetRow(
            sheet, 4,
            "$=ROW()-3", "{{OrderInfo.Standard}}", "{{OrderInfo.RegionName}}", "{{OrderInfo.DealerName}}",
            "{{OrderInfo.SalesPointName}}", "{{OrderInfo.CustomerName}}", "{{OrderInfo.IdentityType}}",
            "{{OrderInfo.IdentitySeries}} {{OrderInfo.IdentityNumber}}", "{{OrderInfo.BirthDate}}",
            "{{OrderInfo.TariffPlanName}}", "{{OrderInfo.PhoneNumber}}", "{{OrderInfo.SimCardIcc}}",
            "{{OrderInfo.BisContractNumber}}", "{{OrderInfo.CreatedAt}}", "{{OrderInfo.UserDescription}}",
            "{{OrderInfo.UserName}}", "{{OrderInfo.PaymentsAmount}}", "{{OrderInfo.OrderState}}");
        sheet.Cell("A5").Value = "$=COUNTA(A{{$enumrowstart}}:A{{$enumrowend}})";
    }

    private static void FillIssue697(IXLWorksheet sheet)
    {
        sheet.Name = "Foglio1";
        SetRow(sheet, 1, "First ", "Second", "Third", "Fourth");
        SetRow(sheet, 2, 2, null, 4);
        SetRow(sheet, 3, null, 1, null, 3);
        SetRow(sheet, 5, 1, null, 3);
        SetRow(sheet, 6, null, 2, null, 4);
    }

    private static void FillIssue768(XLWorkbook workbook)
    {
        var summary = workbook.AddWorksheet("Summary");
        SetRow(summary, 1, "Year 年", "Mon 月", "Amount Saving USD 节省金额(未税)");
        SetRow(summary, 2, "{{summary1.年}}", "{{summary1.月}}", "{{summary1.节省金额}}");
        SetRow(summary, 4, "Year 年", "Mon 月", "Type 类别", "Items 项目", "Amount 总金额(未税)", "Amount Saving RMB 节省金额(未税)", "Amount Saving USD 节省金额(未税)", "Change% 变动率", "Percent% 占比");
        SetRow(summary, 5, "{{summary2.Year 年}}", "{{summary2.Mon 月}}", "{{summary2.Type 类别}}", "{{summary2.Items 项目}}", "{{summary2.总金额}}", "{{summary2.RMB节省金额}}", "{{summary2.USD节省金额}}", "{{summary2.变动率}}", "{{summary2.占比}}");
        summary.Range("A7:I7").Merge();
        summary.Cell("A8").Value = "Mold";
        SetRow(summary, 9, "Year 年", "Mon 月", "Amount Saving USD 节省金额(含税)");
        SetRow(summary, 10, "{{moldsummary.年}}", "{{moldsummary.月}}", "{{moldsummary.节省金额}}");
        SetRow(summary, 12, "Year 年", "Mon 月", "Type 类别", "Items 项目", "Amount 总金额(含税)", "Amount Saving RMB 节省金额(含税)", "Amount Saving USD 节省金额(含税)", "Change% 变动率", "Percent% 占比");
        SetRow(summary, 13, "{{moldsummary2.Year 年}}", "{{moldsummary2.Mon 月}}", "{{moldsummary2.Type 类别}}", "{{moldsummary2.Items 项目}}", "{{moldsummary2.总金额}}", "{{moldsummary2.RMB节省金额}}", "{{moldsummary2.USD节省金额}}", "{{moldsummary2.变动率}}", "{{moldsummary2.占比}}");
        summary.Cell("A16").Value = "{{list.value1}}";
        AddIssue768DetailSheet(workbook, "Details", "details");
        AddIssue768DetailSheet(workbook, "Forcast", "future");
        AddIssue768DetailSheet(workbook, "Mold Details", "mold");
    }

    private static void AddIssue768DetailSheet(XLWorkbook workbook, string name, string marker)
    {
        var sheet = workbook.AddWorksheet(name);
        for (var column = 1; column <= 23; column++)
            sheet.Cell(1, column).Value = $"Header{column}";
        for (var column = 1; column <= 23; column++)
            sheet.Cell(2, column).Value = $"{{{{{marker}.A{column}}}}}";
    }

    private static void FillIssue771(IXLWorksheet sheet)
    {
        SetRow(sheet, 2, null, "YM", "ID", "Level");
        for (var row = 3; row <= 14; row++)
        {
            var list = row - 2;
            var marker = list == 1 ? "list" : $"list{list}";
            SetRow(sheet, row, $"A{list}", $"2025-{list}", $"ID: {{{{{marker}.ID}}}}", $"{{{{{marker}.level}}}}");
        }
    }

    private static void FillIssue773(IXLWorksheet sheet)
    {
        sheet.Cell("A1").Value = "Title";
        sheet.Range("A1:AF1").Merge();
        sheet.Cell("A2").Value = "ID";
        sheet.Cell("B2").Value = "Name";
        sheet.Range("A2:A4").Merge();
        sheet.Range("B2:B4").Merge();
        sheet.Cell("A5").Value = "{{t.Id}}";
        sheet.Cell("B5").Value = "{{t.Name}}";
        sheet.Range("A2:A4").Merge();
        sheet.Range("B2:B4").Merge();
        foreach (var range in new[] { "Y2:AB2", "Y3:Z3", "AA3:AB3", "AC2:AD3", "AE2:AF3" })
            sheet.Range(range).Merge();
        SetRow(sheet, 2, "ID", "Name", null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, "ABCD", null, null, null, "EF", null, "GH");
        SetRow(sheet, 3, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, "AB", null, "CD");
        for (var column = 25; column <= 32; column++)
            sheet.Cell(4, column).Value = ((char)('A' + column - 25)).ToString();
        for (var column = 25; column <= 32; column++)
            sheet.Cell(5, column).Value = $"{{{{t.{(char)('A' + column - 25)}}}}}";
    }

    private static void CreateDateTimeFixture(string path, DateTime value)
    {
        CreateWorkbook(path, sheet =>
        {
            SetRow(sheet, 1, "Name", "Date");
            SetRow(sheet, 2, "Test", value);
        });
    }

    private static void FillEmployeeNumbers(IXLWorksheet sheet, string header)
    {
        SetRow(sheet, 1, header, "Name");
        SetRow(sheet, 2, "E001", "Leo");
        SetRow(sheet, 3, "E002", "Jack");
    }

    private static void FillIssueI4YCLQ(IXLWorksheet sheet)
    {
        sheet.Name = "Sheet4";
        sheet.Cell("A1").Value = "E1";
        SetRow(sheet, 2, "站点编码", "站址名称", "值", "值", "值", "资源ID", "值", "值", "值");
        SetRow(sheet, 3, "P1", "N1", "a", "b", "c", "A1", "A", "B", "C");
        SetRow(sheet, 4, "P2", "N2", "d", "e", "f", "A2", "D", "E", "F");
    }

    private static void FillMergeLimitTemplate(IXLWorksheet sheet)
    {
        SetRow(sheet, 1, "Department", "Name", "Name", "Date");
        SetRow(sheet, 2, "@merge", null, "@mergelimit");
        SetRow(sheet, 3, "HR", "Jack", "Jack", "05.02.2023");
        SetRow(sheet, 4, "HR", "Henry", "Henry", "05.02.2023");
        SetRow(sheet, 5, "HR", "Peter", "Henry", "13.02.2023");
        SetRow(sheet, 6, "Henry", "Mike", "Henry", "15.02.2023");
        SetRow(sheet, 7, "Henry", "Mike", "Henry", "15.02.2023");
        SetRow(sheet, 8, "@endmerge", null, "@endmerge");
        SetRow(sheet, 9, "IT", "Mike", "Mike", "15.02.2023");
        SetRow(sheet, 10, "IT", "Peter", "Peter", "15.02.2023");
        SetRow(sheet, 11, "IT", "Peter", "Peter", "15.02.2023");
    }

    private static void FillMergeTemplate(IXLWorksheet sheet)
    {
        SetRow(sheet, 1, "Department", "Name", "Name", "Date");
        SetRow(sheet, 2, "@merge", null, "@merge");
        SetRow(sheet, 3, "HR", "Jack", "Jack", "05.02.2023");
        SetRow(sheet, 4, "HR", "Henry", "Henry", "05.02.2023");
        SetRow(sheet, 5, "HR", "Peter", "Henry", "13.02.2023");
        SetRow(sheet, 6, "@endmerge", null, "@endmerge");
        SetRow(sheet, 7, "Henry", "Mike", "Mike", "15.02.2023");
        SetRow(sheet, 8, "Henry", "Mike", "Mike", "15.02.2023");
        SetRow(sheet, 9, "@merge", null, "@merge");
        SetRow(sheet, 10, "IT", "Mike", "Mike", "15.02.2023");
        SetRow(sheet, 11, "IT", "Peter", "Peter", "15.02.2023");
        SetRow(sheet, 12, "@endmerge", null, "@endmerge");
    }

    private static void FillMultiSheet(XLWorkbook workbook)
    {
        for (var index = 1; index <= 3; index++)
        {
            var sheet = workbook.AddWorksheet($"Sheet{index}");
            var rows = index == 3 ? 5 : 12;
            var columns = index == 3 ? 2 : 4;
            for (var row = 1; row <= rows; row++)
            for (var column = 1; column <= columns; column++)
                sheet.Cell(row, column).Value = index == 1 ? 2 : index == 2 ? 1 : 3;
        }
    }

    private static void FillParametrizedSheet(XLWorkbook workbook)
    {
        var first = workbook.AddWorksheet("Sheet1");
        SetRow(first, 1, "{{Funds.Id}}", "{{Funds.Name}}", "{{Funds.Identity.Id}}", "{{Funds.Identity.Type}}", "{{Funds.SetupDate.Year}}");
        var funds = workbook.AddWorksheet("$Funds$");
        SetRow(funds, 1, "{{Id}}", "{{Name}}", "{{SetupDate}}");
        SetRow(funds, 3, "{{NetValues.Date}}", "{{NetValues.Value}}");
        var third = workbook.AddWorksheet("Sheet3");
        SetRow(third, 1, "{{Funds.Name}}", "{{Funds.Latest.Date}}", "{{Funds.Latest.NetValue}}");
    }

    private static void FillQueryRange(XLWorkbook workbook)
    {
        var sheet = workbook.AddWorksheet("Worksheet");
        var accounts = UserAccounts(3).ToArray();
        SetRow(sheet, 3, null, null, "Name", "BoD", "Age");
        for (var index = 0; index < accounts.Length; index++)
        {
            var account = accounts[index];
            var date = DateTime.ParseExact(
                account.BirthDate,
                "dd/MM/yyyy",
                System.Globalization.CultureInfo.InvariantCulture);
            SetRow(sheet, index + 4, null, null, account.Name, date, account.Age);
        }
    }

    private static void FillConditionalTemplate(IXLWorksheet sheet)
    {
        FillGroupTemplate(sheet);
        sheet.Cell("A4").Value = "@if(name == Jack)\n{{employees.name}}\n@elseif(name == Neo)\nTest {{employees.name}}\n@else\n{{employees.department}}\n@endif";
    }

    private static void FillGroupTemplate(IXLWorksheet sheet)
    {
        SetRow(sheet, 1, "Name", "Department");
        sheet.Cell("A2").Value = "@group";
        sheet.Cell("A3").Value = "@header{{employees.name}}";
        sheet.Range("A3:B3").Merge();
        sheet.Cell("A4").Value = "{{employees.name}}";
        sheet.Cell("B4").Value = "{{employees.department}}";
        sheet.Cell("A5").Value = "@endgroup";
        sheet.Cell("A6").Value = "Text after";
        sheet.Range("A7:A8").Merge();
        sheet.Cell("A7").Value = "Text after";
    }

    private static void FillCenterEmptyTemplate(IXLWorksheet sheet)
    {
        sheet.Cell("A1").Value = "{{Tests.test1}}";
        sheet.Cell("B1").Value = "{{Tests.test2}}";
        sheet.Cell("C7").Value = "{{$rowindex}}";
        sheet.Cell("A8").Value = "test1";
        sheet.Cell("B8").Value = "test2";
        for (var row = 9; row <= 20; row++)
            SetRow(sheet, row, null, null);
    }

    private static void FillComplexTemplate(XLWorkbook workbook, bool prefixed)
    {
        for (var index = 1; index <= 2; index++)
        {
            var sheet = workbook.AddWorksheet($"Sheet{index}");
            sheet.Cell("A1").Value = "{{title}}";
            sheet.Range("A1:C1").Merge();
            SetRow(sheet, 2, "Managers", "name", "department");
            SetRow(sheet, 3, prefixed ? string.Empty : null, "{{managers.name}}", "{{managers.department}}");
            SetRow(sheet, 4, "Employees", "name", "department");
            SetRow(sheet, 5, prefixed ? string.Empty : null, "{{employees.name}}", "{{employees.department}}");
        }
    }

    private static void FillGithubProjectsTemplate(IXLWorksheet sheet)
    {
        sheet.Range("A1:A4").Merge();
        sheet.Range("B1:D4").Merge();
        sheet.Cell("B1").Value = "{{User}} Github Projects";
        SetRow(sheet, 5, "Name", "Link", "Star", "CreateTime");
        SetRow(sheet, 6, "{{Projects.Name}}", "{{Projects.Link}}", "{{Projects.Star}}", "{{Projects.CreateTime}}");
        sheet.Cell("C7").Value = "Total Star : {{TotalStar}}";
    }

    private static void FillTrimmedRows(IXLWorksheet sheet)
    {
        var rows = UserAccounts(9).ToArray();
        for (var row = 0; row < rows.Length; row++)
        {
            var account = rows[row];
            SetRow(sheet, row + 2, account.Name, account.Age, account.Mail, account.Points);
        }
    }

    private static void FillAutoCheckFormat(IXLWorksheet sheet)
    {
        SetRow(sheet, 1, "bool", "datetime", "string", "guid");
        for (var row = 2; row <= 38; row++)
        {
            var index = row - 2;
            SetRow(
                sheet,
                row,
                index switch { 0 => 1, 1 => 0, 2 => true, 3 => false, _ => null },
                index switch
                {
                    0 => "05/29/2015",
                    1 => "Friday, 29 May 2015",
                    2 => "Friday, 29 May 2015 05:50",
                    3 => "Friday, 29 May 2015 05:50 AM",
                    4 => "Friday, 29 May 2015 5:50",
                    _ => "2015-05-29"
                },
                $"A{index + 1}",
                new Guid(index + 1, 0, 0, new byte[8]));
        }
    }

    private static void FillUserAccountHeaders(IXLWorksheet sheet, bool includeIgnored, bool useTypedDates)
    {
        SetRow(sheet, 1, "ID", "Name", "BoD", "Age", "VIP", "Mail", "Points", includeIgnored ? "IgnoredProperty" : null);
        if (!useTypedDates)
            return;
        sheet.Column("C").Style.DateFormat.Format = "dd/MM/yyyy";
    }

    private static void FillUserAccounts(IXLWorksheet sheet, int count, bool includeIgnored, bool useTypedDates)
    {
        var accounts = UserAccounts(count).ToArray();
        for (var row = 0; row < accounts.Length; row++)
        {
            var account = accounts[row];
            object date = useTypedDates
                ? DateTime.ParseExact(account.BirthDate, "dd/MM/yyyy", System.Globalization.CultureInfo.InvariantCulture)
                : account.BirthDate;
            SetRow(
                sheet,
                row + 2,
                account.Id,
                account.Name,
                date,
                account.Age,
                account.Vip,
                account.Mail,
                account.Points,
                includeIgnored ? (object?)null : null);
        }
    }

    private static IEnumerable<(string Id, string Name, string BirthDate, int Age, bool Vip, string Mail, double Points)> UserAccounts(int count)
    {
        for (var index = 0; index < count; index++)
        {
            var ordinal = index + 1;
            var birthDate = new DateTime(
                2000 + index / 365,
                index % 12 + 1,
                index % 20 + 1);
            yield return (
                $"00000000-0000-4000-8000-{ordinal:D12}",
                $"Account-{ordinal:D3}",
                birthDate.ToString("dd/MM/yyyy", System.Globalization.CultureInfo.InvariantCulture),
                20 + index % 50,
                index % 2 == 1,
                $"account-{ordinal:D3}@example.test",
                1000.25 + index * 1.75);
        }
    }

    private static void ConvertInlineStringsToSharedStrings(string path, bool duplicateEntries)
    {
        XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        var strings = new List<string>();
        var indexes = new Dictionary<string, int>(StringComparer.Ordinal);

        using (var archive = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            foreach (var entry in archive.Entries
                         .Where(entry => Regex.IsMatch(
                             entry.FullName,
                             @"^xl/worksheets/sheet[0-9]+\.xml$",
                             RegexOptions.CultureInvariant))
                         .ToArray())
            {
                XDocument document;
                using (var reader = new StreamReader(entry.Open()))
                    document = XDocument.Load(reader);

                foreach (var cell in document.Descendants(main + "c")
                             .Where(cell => (string?)cell.Attribute("t") == "inlineStr"))
                {
                    var text = cell.Element(main + "is")?.Elements(main + "t")
                                   .Select(node => node.Value)
                                   .Aggregate(string.Empty, (left, right) => left + right)
                               ?? string.Empty;
                    if (!indexes.TryGetValue(text, out var index) || duplicateEntries)
                    {
                        index = strings.Count;
                        strings.Add(text);
                        if (!duplicateEntries)
                            indexes[text] = index;
                    }

                    cell.SetAttributeValue("t", "s");
                    cell.Element(main + "is")?.Remove();
                    cell.Add(new XElement(main + "v", index));
                }

                ReplaceEntry(archive, entry,                 document.ToString(System.Xml.Linq.SaveOptions.DisableFormatting));
            }

            var sharedEntry = archive.GetEntry("xl/sharedStrings.xml");
            var sharedStrings = new XDocument(
                new XElement(
                    main + "sst",
                    new XAttribute("count", strings.Count),
                    new XAttribute("uniqueCount", strings.Count),
                    strings.Select(value =>
                        new XElement(main + "si",
                            new XElement(main + "t", value)))));
            if (sharedEntry is not null)
                sharedEntry.Delete();
            using var sharedWriter = new StreamWriter(archive.CreateEntry("xl/sharedStrings.xml").Open());
            sharedWriter.Write(sharedStrings.ToString(System.Xml.Linq.SaveOptions.DisableFormatting));
        }

        AddSharedStringsPackageParts(path);
    }

    private static void AddSharedStringsPackageParts(string path)
    {
        XNamespace relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
        XNamespace contentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);

        var workbookRelationshipsEntry = archive.GetEntry("xl/_rels/workbook.xml.rels")!;
        XDocument workbookRelationships;
        using (var reader = new StreamReader(workbookRelationshipsEntry.Open()))
            workbookRelationships = XDocument.Load(reader);
        if (!workbookRelationships.Root!.Elements(relationships + "Relationship")
                .Any(node => (string?)node.Attribute("Type") ==
                             "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"))
        {
            var identifiers = workbookRelationships.Root.Elements(relationships + "Relationship")
                .Select(node => ((string?)node.Attribute("Id") ?? string.Empty))
                .Where(value => value.StartsWith("rId", StringComparison.Ordinal))
                .Select(value => int.TryParse(value[3..], out var identifier) ? identifier : 0);
            workbookRelationships.Root.Add(
                new XElement(
                    relationships + "Relationship",
                    new XAttribute("Id", $"rId{identifiers.DefaultIfEmpty().Max() + 1}"),
                    new XAttribute(
                        "Type",
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"),
                    new XAttribute("Target", "sharedStrings.xml")));
        }

        ReplaceEntry(
            archive,
            workbookRelationshipsEntry,
            workbookRelationships.ToString(System.Xml.Linq.SaveOptions.DisableFormatting));

        var contentTypesEntry = archive.GetEntry("[Content_Types].xml")!;
        XDocument contentTypesDocument;
        using (var reader = new StreamReader(contentTypesEntry.Open()))
            contentTypesDocument = XDocument.Load(reader);
        if (!contentTypesDocument.Root!.Elements(contentTypes + "Override")
                .Any(node => (string?)node.Attribute("PartName") == "/xl/sharedStrings.xml"))
        {
            contentTypesDocument.Root.Add(
                new XElement(
                    contentTypes + "Override",
                    new XAttribute("PartName", "/xl/sharedStrings.xml"),
                    new XAttribute(
                        "ContentType",
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml")));
        }

        ReplaceEntry(
            archive,
            contentTypesEntry,
            contentTypesDocument.ToString(System.Xml.Linq.SaveOptions.DisableFormatting));
    }

    private static void EnsureSelfClosingRows(string path)
    {
        RewriteWorksheet(path, xml =>
        {
            XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var document = XDocument.Parse(xml);
            var root = document.Root!;
            root.Element(main + "dimension")!.SetAttributeValue("ref", "A1:XFD10");
            var sheetData = root.Element(main + "sheetData")!;
            foreach (var rowNumber in new[] { 3, 5, 6, 7, 8, 9 })
            {
                var existing = sheetData.Elements(main + "row")
                    .SingleOrDefault(row => (int?)row.Attribute("r") == rowNumber);
                existing?.Remove();
                sheetData.Add(new XElement(main + "row", new XAttribute("r", rowNumber)));
            }

            sheetData.ReplaceNodes(
                sheetData.Elements(main + "row")
                    .OrderBy(row => (int)row.Attribute("r")!));
            return document.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
        });
    }

    private static void RemoveDimension(string path)
    {
        RewriteWorksheet(path, xml =>
        {
            var document = XDocument.Parse(xml);
            document.Root!.Elements()
                .FirstOrDefault(element => element.Name.LocalName == "dimension")
                ?.Remove();
            return document.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
        });
    }

    private static void PrefixWorksheetXml(string path)
    {
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        foreach (var entry in archive.Entries
                     .Where(entry => Regex.IsMatch(
                         entry.FullName,
                         @"^xl/worksheets/sheet[0-9]+\.xml$",
                         RegexOptions.CultureInvariant))
                     .ToArray())
        {
            using var reader = new StreamReader(entry.Open());
            var xml = reader.ReadToEnd();
            reader.Dispose();
            if (!xml.Contains("/spreadsheetml/2006/main", StringComparison.Ordinal))
                continue;
            var document = XDocument.Parse(xml);
            XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            if (document.Root!.Name.Namespace != main)
                continue;
            foreach (var attribute in document.Root.Attributes()
                         .Where(attribute => attribute.IsNamespaceDeclaration &&
                                            attribute.Value == main.NamespaceName)
                         .ToArray())
                attribute.Remove();
            document.Root.SetAttributeValue(XNamespace.Xmlns + "x", main);
            ReplaceEntry(archive, entry, document.ToString(System.Xml.Linq.SaveOptions.DisableFormatting));
        }
    }

    private static void RestoreControlCharacterEscapes(string path)
    {
        RewritePackage(path, xml => xml
            .Replace("_x005F_x00", "_x00", StringComparison.Ordinal)
            .Replace("_x005F_x007F_", "_x007F_", StringComparison.Ordinal));
    }

    private static void EnsureEmptyCells(string path, params string[] references)
    {
        XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        foreach (var entry in archive.Entries
                     .Where(entry => Regex.IsMatch(
                         entry.FullName,
                         @"^xl/worksheets/sheet[0-9]+\.xml$",
                         RegexOptions.CultureInvariant))
                     .ToArray())
        {
            XDocument document;
            using (var reader = new StreamReader(entry.Open()))
                document = XDocument.Load(reader);
            var sheetData = document.Root!.Element(main + "sheetData")!;
            foreach (var reference in references)
            {
                var match = Regex.Match(reference, @"^([A-Z]+)([0-9]+)$", RegexOptions.CultureInvariant);
                var rowNumber = int.Parse(match.Groups[2].Value);
                var row = sheetData.Elements(main + "row")
                    .SingleOrDefault(node => (int?)node.Attribute("r") == rowNumber);
                if (row is null)
                {
                    row = new XElement(main + "row", new XAttribute("r", rowNumber));
                    sheetData.Add(row);
                }
                if (row.Elements(main + "c")
                    .All(cell => (string?)cell.Attribute("r") != reference))
                    row.Add(new XElement(main + "c", new XAttribute("r", reference)));
            }

            foreach (var row in sheetData.Elements(main + "row"))
            {
                row.ReplaceNodes(
                    row.Elements(main + "c")
                        .OrderBy(cell => ColumnNumber((string?)cell.Attribute("r"))));
            }
            sheetData.ReplaceNodes(
                sheetData.Elements(main + "row")
                    .OrderBy(row => (int)row.Attribute("r")!));
            ReplaceEntry(archive, entry, document.ToString(System.Xml.Linq.SaveOptions.DisableFormatting));
        }
    }

    private static void EnsureEmptyRows(string path, params int[] rowNumbers)
    {
        XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        RewriteWorksheet(path, xml =>
        {
            var document = XDocument.Parse(xml);
            var sheetData = document.Root!.Element(main + "sheetData")!;
            foreach (var rowNumber in rowNumbers)
            {
                if (sheetData.Elements(main + "row")
                    .All(row => (int?)row.Attribute("r") != rowNumber))
                    sheetData.Add(new XElement(main + "row", new XAttribute("r", rowNumber)));
            }
            sheetData.ReplaceNodes(
                sheetData.Elements(main + "row")
                    .OrderBy(row => (int)row.Attribute("r")!));
            return document.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
        });
    }

    private static void SetWorksheetDimension(string path, string dimension)
    {
        RewriteWorksheet(path, xml =>
        {
            var document = XDocument.Parse(xml);
            document.Root!.Elements()
                .First(element => element.Name.LocalName == "dimension")
                .SetAttributeValue("ref", dimension);
            return document.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
        });
    }

    private static int ColumnNumber(string? reference)
    {
        var letters = reference is null
            ? string.Empty
            : new string(reference.TakeWhile(char.IsLetter).ToArray());
        return letters.Aggregate(0, (value, letter) => (value * 26) + letter - 'A' + 1);
    }

    private static void ReplaceEntry(ZipArchive archive, ZipArchiveEntry entry, string content)
    {
        var fullName = entry.FullName;
        entry.Delete();
        using var writer = new StreamWriter(archive.CreateEntry(fullName).Open());
        writer.Write(content);
    }

    public static void CreateDuplicateNumberFormat(string path)
    {
        using (var workbook = new XLWorkbook())
        {
            var sheet = workbook.AddWorksheet("SyntheticPlan");
            for (var row = 1; row <= 20; row++)
            {
                sheet.Cell(row, 1).Value = row;
                sheet.Cell(row, 2).Value = "synthetic-row";
                sheet.Cell(row, 3).Value = row == 20 ? "synthetic-772" : $"row-{row}";
            }
            workbook.SaveAs(path);
        }

        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        var entry = archive.GetEntry("xl/styles.xml")!;
        using var reader = new StreamReader(entry.Open());
        var document = XDocument.Parse(reader.ReadToEnd());
        reader.Dispose();
        entry.Delete();

        XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        var root = document.Root!;
        root.Element(main + "numFmts")?.Remove();
        root.AddFirst(
            new XElement(
                main + "numFmts",
                new XAttribute("count", 2),
                new XElement(
                    main + "numFmt",
                    new XAttribute("numFmtId", 164),
                    new XAttribute("formatCode", "0")),
                new XElement(
                    main + "numFmt",
                    new XAttribute("numFmtId", 164),
                    new XAttribute("formatCode", "0.00"))));

        using var writer = new StreamWriter(archive.CreateEntry(entry.FullName).Open());
        writer.Write(document.ToString(System.Xml.Linq.SaveOptions.DisableFormatting));
    }

    public static void CreateStrict(string path)
    {
        using (var workbook = new XLWorkbook())
        {
            for (var index = 1; index <= 3; index++)
            {
                var sheet = workbook.AddWorksheet($"Sheet{index}");
                sheet.Cell("A1").Value = "title1";
                sheet.Cell("B1").Value = "title2";
                sheet.Cell("C1").Value = "title3";
                sheet.Cell("A2").Value = "value1";
                sheet.Cell("B2").Value = "value2";
                sheet.Cell("C2").Value = "value3";
            }
            workbook.SaveAs(path);
        }
        RewritePackage(path, xml => xml
            .Replace(
                "http://schemas.openxmlformats.org/drawingml/2006/main",
                "http://purl.oclc.org/ooxml/drawingml/main")
            .Replace(
                "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
                "http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes")
            .Replace(
                "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
                "http://purl.oclc.org/ooxml/officeDocument/extendedProperties")
            .Replace(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
                "http://purl.oclc.org/ooxml/officeDocument/relationships/extendedProperties")
            .Replace(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
                "http://purl.oclc.org/ooxml/officeDocument/relationships")
            .Replace(
                "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                "http://purl.oclc.org/ooxml/spreadsheetml/main"));
    }

    public static void WriteLegacyOleHeader(string path)
    {
        var header = new byte[512];
        byte[] signature = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
        signature.CopyTo(header, 0);
        header[24] = 0x3E;
        header[26] = 0x03;
        header[28] = 0xFE;
        header[29] = 0xFF;
        header[30] = 0x09;
        header[32] = 0x06;
        header.AsSpan(48, 4).Fill(0xFF);
        header[56] = 0x00;
        header[57] = 0x10;
        header.AsSpan(60, 4).Fill(0xFF);
        header.AsSpan(68, 4).Fill(0xFF);
        header.AsSpan(76, 436).Fill(0xFF);
        File.WriteAllBytes(path, header);
    }

    public static void CreateSingleCellDimension(string path)
    {
        using (var workbook = new XLWorkbook())
        {
            workbook.AddWorksheet().Cell("C2").Value = "B";
            workbook.SaveAs(path);
        }
        RewriteWorksheet(path, xml => xml.Replace("ref=\"A1:C2\"", "ref=\"C2\""));
    }

    public static void CreateWithoutCellReferences(string path)
    {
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
    }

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

    private static void RewritePackage(string path, Func<string, string> rewrite)
    {
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        foreach (var entry in archive.Entries
                     .Where(entry => entry.FullName.EndsWith(".xml", StringComparison.Ordinal) ||
                                     entry.FullName.EndsWith(".rels", StringComparison.Ordinal))
                     .ToArray())
        {
            using var reader = new StreamReader(entry.Open());
            var content = reader.ReadToEnd();
            reader.Dispose();
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(entry.FullName).Open());
            writer.Write(rewrite(content));
        }
    }
}
