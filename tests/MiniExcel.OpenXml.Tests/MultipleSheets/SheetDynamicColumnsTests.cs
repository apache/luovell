using ClosedXML.Excel;

namespace MiniExcelLib.OpenXml.Tests.MultipleSheets;

public class SheetDynamicColumnsTests
{
    [Fact]
    public void ExportUsesEachSheetKeyForHeadersOrderAndWidths()
    {
        var rows = new[] { new { Id = 7, Name = "Ada" } };
        var sheets = new Dictionary<string, object>
        {
            ["people"] = rows,
            ["owners"] = rows,
            ["archive"] = rows,
            ["other"] = rows,
            ["raw"] = rows
        };
        DynamicExcelColumn[] defaults = [new DynamicExcelColumn("Name") { Name = "Full name", Width = 16 }];
        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns = defaults,
            DynamicSheets =
            [
                new DynamicExcelSheetAttribute("owners")
                {
                    DynamicColumns = [new DynamicExcelColumn("Name") { Name = "Owner", Index = 1, Width = 20 }]
                },
                new DynamicExcelSheetAttribute("people")
                {
                    Name = "Contacts",
                    DynamicColumns = [new DynamicExcelColumn("Name") { Name = "Contact", Index = 0, Width = 32 }]
                },
                new DynamicExcelSheetAttribute("archive") { Name = "History" },
                new DynamicExcelSheetAttribute("raw") { DynamicColumns = [] }
            ]
        };

        using var stream = new MemoryStream();
        MiniExcelV2.Exporters.GetOpenXmlExporter().Export(stream, sheets, configuration: configuration);

        Assert.Same(defaults, configuration.DynamicColumns);
        using var workbook = new XLWorkbook(stream);
        var contacts = workbook.Worksheet("Contacts");
        Assert.Equal("Contact", contacts.Cell("A1").GetString());
        Assert.Equal("Ada", contacts.Cell("A2").GetString());
        Assert.Equal("Id", contacts.Cell("B1").GetString());
        Assert.Equal(7, contacts.Cell("B2").GetDouble());
        Assert.Equal(32, contacts.Column(1).Width, 2);
        var owners = workbook.Worksheet("owners");
        Assert.Equal("Owner", owners.Cell("B1").GetString());
        Assert.Equal("Ada", owners.Cell("B2").GetString());
        Assert.Equal(20, owners.Column(2).Width, 2);
        Assert.Equal("Full name", workbook.Worksheet("History").Cell("B1").GetString());
        Assert.Equal("Full name", workbook.Worksheet("other").Cell("B1").GetString());
        Assert.Equal(16, workbook.Worksheet("other").Column(2).Width, 2);
        Assert.Equal("Name", workbook.Worksheet("raw").Cell("B1").GetString());
    }

    [Fact]
    public async Task ExportAsyncAppliesSheetColumnsToAsyncRows()
    {
        var rows = new[] { new Dictionary<string, object> { ["Id"] = 7, ["Name"] = "Ada" } };
        var sheets = new Dictionary<string, object> { ["people"] = rows.ToAsyncEnumerable(), ["other"] = rows };
        var configuration = new OpenXmlConfiguration
        {
            DynamicSheets =
            [
                new DynamicExcelSheetAttribute("people")
                {
                    DynamicColumns = [new DynamicExcelColumn("Name") { Name = "Contact", Index = 0 }]
                }
            ]
        };

        using var stream = new MemoryStream();
        await MiniExcelV2.Exporters.GetOpenXmlExporter().ExportAsync(stream, sheets, configuration: configuration);

        using var workbook = new XLWorkbook(stream);
        Assert.Equal("Contact", workbook.Worksheet("people").Cell("A1").GetString());
        Assert.Equal("Ada", workbook.Worksheet("people").Cell("A2").GetString());
        Assert.Equal("Name", workbook.Worksheet("other").Cell("B1").GetString());
    }

    [Fact]
    public async Task SaveAsAsyncFiltersAndReordersReaderColumnsPerSheet()
    {
        using var table = new DataTable();
        table.Columns.Add("Id", typeof(int));
        table.Columns.Add("Name");
        table.Columns.Add("City");
        table.Rows.Add(7, "Ada", "London");
        using var people = table.CreateDataReader();
        using var cities = table.CreateDataReader();
        var sheets = new Dictionary<string, object> { ["people"] = people, ["cities"] = cities };
        var configuration = new MiniExcelLibs.OpenXml.OpenXmlConfiguration
        {
            DynamicColumnFirst = true,
            DynamicColumns = [new DynamicExcelColumn("City") { Name = "Location" }],
            DynamicSheets =
            [
                new MiniExcelLibs.Attributes.DynamicExcelSheetAttribute("people")
                {
                    DynamicColumns =
                    [
                        new DynamicExcelColumn("Name") { Name = "Contact", Index = 0, Width = 24 },
                        new DynamicExcelColumn("Id") { Index = 1 }
                    ]
                }
            ]
        };

        using var stream = new MemoryStream();
        await MiniExcelLibs.MiniExcel.SaveAsAsync(stream, sheets, configuration: configuration);

        using var workbook = new XLWorkbook(stream);
        var contacts = workbook.Worksheet("people");
        Assert.Equal("Contact", contacts.Cell("A1").GetString());
        Assert.Equal("Ada", contacts.Cell("A2").GetString());
        Assert.Equal(24, contacts.Column(1).Width, 2);
        Assert.Equal(7, contacts.Cell("B2").GetDouble());
        Assert.Equal(2, contacts.ColumnsUsed().Count());
        Assert.Equal("Location", workbook.Worksheet("cities").Cell("A1").GetString());
        Assert.Equal("London", workbook.Worksheet("cities").Cell("A2").GetString());
        Assert.Single(workbook.Worksheet("cities").ColumnsUsed());
    }

    [Fact]
    public void SaveAsUsesTableNamesForSheetColumnsThroughV1()
    {
        using var data = new DataSet();
        foreach (var name in new[] { "people", "other" })
        {
            var table = data.Tables.Add(name);
            table.Columns.Add("Id", typeof(int));
            table.Columns.Add("Name");
            table.Rows.Add(7, "Ada");
        }
        var configuration = new MiniExcelLibs.OpenXml.OpenXmlConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("Id") { Name = "Number", Index = 1, Width = 18 }],
            DynamicSheets =
            [
                new MiniExcelLibs.Attributes.DynamicExcelSheetAttribute("people")
                {
                    DynamicColumns = [new DynamicExcelColumn("Name") { Name = "Contact", Index = 0 }]
                }
            ]
        };

        using var stream = new MemoryStream();
        MiniExcelLibs.MiniExcel.SaveAs(stream, data, configuration: configuration);

        using var workbook = new XLWorkbook(stream);
        Assert.Equal("Contact", workbook.Worksheet("people").Cell("A1").GetString());
        Assert.Equal("Ada", workbook.Worksheet("people").Cell("A2").GetString());
        var other = workbook.Worksheet("other");
        Assert.Equal("Name", other.Cell("A1").GetString());
        Assert.Equal("Number", other.Cell("B1").GetString());
        Assert.Equal(7, other.Cell("B2").GetDouble());
        Assert.Equal(18, other.Column(2).Width, 2);
    }
}
