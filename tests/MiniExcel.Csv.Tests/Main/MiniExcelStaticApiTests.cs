using Apache.Luovell.OpenXml.FluentMapping;

namespace Apache.Luovell.Csv.Tests.Main;

public class MiniExcelStaticApiTests
{
    [Fact]
    public void LuovellInstanceQueriesStronglyTypedRows()
    {
        var lv = new Luovell();
        var path = PathHelper.GetFile("xlsx/TestDynamicQueryBasic.xlsx");

        var row = lv.Query<TestRow>(path).First();

        Assert.Equal("MiniExcel", row.Column1);
        Assert.Equal(1, row.Column2);
    }

    [Fact]
    public void LuovellInstanceQueriesDynamicRowsWithHeaders()
    {
        var lv = new Luovell();
        var path = PathHelper.GetFile("xlsx/TestDynamicQueryBasic.xlsx");

        var row = lv.Query(path, hasHeaderRow: true).First();

        Assert.Equal("MiniExcel", row.Column1);
        Assert.Equal(1, row.Column2);
    }

    [Fact]
    public void StaticApiAcceptsFormatSpecificConfigurations()
    {
        IConfiguration openXmlConfiguration = new OpenXmlConfiguration();
        IConfiguration csvConfiguration = new CsvConfiguration();

        Assert.NotNull(openXmlConfiguration);
        Assert.NotNull(csvConfiguration);
    }

    [Fact]
    public void StaticApiQueriesOpenXmlWithConfiguration()
    {
        var path = PathHelper.GetFile("xlsx/TestDynamicQueryBasic.xlsx");
        var configuration = new OpenXmlConfiguration
        {
            IgnoreEmptyRows = true
        };

        var rows = MiniExcel.Query<TestRow>(
            path,
            configuration: configuration).ToList();

        Assert.Equal(2, rows.Count);
        Assert.Equal("MiniExcel", rows[0].Column1);
    }

    [Fact]
    public void StaticApiQueriesTables()
    {
        var path = PathHelper.GetFile("xlsx/TestQueryTable.xlsx");
        var rows = MiniExcel.QueryTable(path).ToList();

        Assert.NotEmpty(rows);
    }

    [Fact]
    public async Task StaticApiSupportsAsyncCsvReader()
    {
        using var stream = new MemoryStream("Column1,Column2\nMiniExcel,1\n"u8.ToArray());

        using var reader = await MiniExcel.GetReaderAsync(
            stream,
            useHeaderRow: true,
            excelType: ExcelType.CSV);

        Assert.True(await reader.ReadAsync());
        Assert.Equal("MiniExcel", reader.GetValue(0));
    }

    [Fact]
    public async Task StaticApiSupportsFluentMappings()
    {
        var registry = new MappingRegistry();
        registry.Configure<TestRow>(configuration =>
        {
            configuration.Property(row => row.Column1).ToCell("A1");
            configuration.Property(row => row.Column2).ToCell("B1");
        });

        var expected = new[]
        {
            new TestRow { Column1 = "MiniExcel", Column2 = 1 }
        };

        using var stream = new MemoryStream();
        await MiniExcel.SaveAsAsync(stream, expected, registry);

        stream.Position = 0;
        var actual = MiniExcel.Query<TestRow>(stream, registry).Single();

        Assert.Equal(expected[0].Column1, actual.Column1);
        Assert.Equal(expected[0].Column2, actual.Column2);
    }

    [Fact]
    public void LuovellInstanceConvertsXlsxToPdf()
    {
        var lv = new Luovell();
        var inputPath = PathHelper.GetFile("xlsx/TestDynamicQueryBasic.xlsx");
        var outputPath = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid():N}.pdf");

        try
        {
            lv.ConvertToPdf(inputPath, outputPath);

            Assert.True(File.Exists(outputPath));
            Assert.True(new FileInfo(outputPath).Length > 0);
        }
        finally
        {
            File.Delete(outputPath);
        }
    }

    [Fact]
    public void LuovellInstanceFillsWordTemplates()
    {
        var templatePath = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid():N}.docx");
        var outputPath = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid():N}.docx");

        try
        {
            using (var document = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Create(
                templatePath,
                DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
            {
                var mainPart = document.AddMainDocumentPart();
                mainPart.Document = new DocumentFormat.OpenXml.Wordprocessing.Document(
                    new DocumentFormat.OpenXml.Wordprocessing.Body(
                        new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                            new DocumentFormat.OpenXml.Wordprocessing.Run(
                                new DocumentFormat.OpenXml.Wordprocessing.Text("{{title}}")))));
                mainPart.Document.Save();
            }

            var lv = new Luovell();
            lv.SaveAsByTemplate(
                outputPath,
                templatePath,
                new Dictionary<string, object> { ["title"] = "Monthly report" });

            Assert.True(File.Exists(outputPath));
            Assert.True(new FileInfo(outputPath).Length > 0);
        }
        finally
        {
            File.Delete(templatePath);
            File.Delete(outputPath);
        }
    }

    private sealed class TestRow
    {
        public string? Column1 { get; set; }
        public int Column2 { get; set; }
    }
}
