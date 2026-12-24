using System.Drawing;
using MiniExcelLib.OpenXml.Styles;

namespace MiniExcelLib.OpenXml.Tests.Configuration;

public class OpenXmlHeaderStyleTests
{
    private readonly OpenXmlExporter _exporter = MiniExcelV2.Exporters.GetOpenXmlExporter();
    private readonly OpenXmlImporter _importer = MiniExcelV2.Importers.GetOpenXmlImporter();

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task FontColor_AppliesOnlyToHeaderCells(bool useAsync)
    {
        using var stream = new MemoryStream();
        var values = new[] { new { Product = "Notebook", Quantity = 3 } };
        var config = new OpenXmlConfiguration();
        config.StyleOptions.HeaderStyle = new OpenXmlHeaderStyle
        {
            FontColor = Color.FromArgb(0x0712AB34),
            BackgroundColor = Color.LightBlue
        };

        if (useAsync)
            await _exporter.ExportAsync(stream, values, configuration: config);
        else
            _exporter.Export(stream, values, configuration: config);

        stream.Position = 0;
        var cells = _importer.QueryCellsWithMetadata(stream).ToDictionary(cell => cell.Reference);
        Assert.Equal("0712AB34", cells["A1"].FontColor?.Rgb);
        Assert.Equal("0712AB34", cells["B1"].FontColor?.Rgb);
        Assert.Equal("FF000000", cells["A2"].FontColor?.Rgb);
        Assert.Equal("FF000000", cells["B2"].FontColor?.Rgb);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FontColor_DefaultsToWhite(bool configureBackground)
    {
        using var stream = new MemoryStream();
        var config = new OpenXmlConfiguration();
        if (configureBackground)
            config.StyleOptions.HeaderStyle = new OpenXmlHeaderStyle { BackgroundColor = Color.Navy };

        _exporter.Export(stream, new[] { new { Product = "Notebook" } }, configuration: config);

        stream.Position = 0;
        var header = _importer.QueryCellsWithMetadata(stream).First();
        Assert.Equal("FFFFFFFF", header.FontColor?.Rgb);
    }

    [Fact]
    public void FontColor_IsIgnoredWhenTableStylesAreDisabled()
    {
        using var stream = new MemoryStream();
        var config = new OpenXmlConfiguration { TableStyles = TableStyles.None };
        config.StyleOptions.HeaderStyle = new OpenXmlHeaderStyle { FontColor = Color.Red };

        _exporter.Export(stream, new[] { new { Product = "Notebook" } }, configuration: config);

        stream.Position = 0;
        var header = _importer.QueryCellsWithMetadata(stream).First();
        Assert.Null(header.FontColor);
    }
}
