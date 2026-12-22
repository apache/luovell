using MiniExcelLib.Tests.Common.Utils;

namespace MiniExcelLib.OpenXml.Tests.Issues;

// https://github.com/apache/luovell/issues/1152
public class Issue1152Tests
{
    private readonly OpenXmlExporter _excelExporter = MiniExcelV2.Exporters.GetOpenXmlExporter();
    private readonly OpenXmlImporter _excelImporter = MiniExcelV2.Importers.GetOpenXmlImporter();

    [Fact]
    public void RenamedColumnFromQueryAsDataTable_IsExportedWithNewName()
    {
        using var source = AutoDeletingPath.Create();
        using var target = AutoDeletingPath.Create();
        _excelExporter.Export(source.ToString(), new[] { new { old = "a", other = "b" } });

        using var table = _excelImporter.QueryAsDataTable(source.ToString());
        table.Columns["old"]!.ColumnName = "new";
        _excelExporter.Export(target.ToString(), table);

        var rows = _excelImporter.Query(target.ToString()).ToList();
        Assert.Equal("new", rows[0].A);
        Assert.Equal("other", rows[0].B);
        Assert.Equal("a", rows[1].A);
        Assert.Equal("b", rows[1].B);
    }

    [Fact]
    public async Task RenamedColumnFromQueryAsDataTableAsync_IsExportedWithNewName()
    {
        using var source = AutoDeletingPath.Create();
        using var target = AutoDeletingPath.Create();
        await _excelExporter.ExportAsync(source.ToString(), new[] { new { old = "a", other = "b" } });

        using var table = await _excelImporter.QueryAsDataTableAsync(source.ToString());
        table.Columns["old"]!.ColumnName = "new";
        await _excelExporter.ExportAsync(target.ToString(), table);

        var rows = _excelImporter.Query(target.ToString()).ToList();
        Assert.Equal("new", rows[0].A);
        Assert.Equal("other", rows[0].B);
        Assert.Equal("a", rows[1].A);
        Assert.Equal("b", rows[1].B);
    }

    [Fact]
    public void ExplicitCaptionSetAfterQueryAsDataTable_StillWinsOverColumnName()
    {
        using var source = AutoDeletingPath.Create();
        using var target = AutoDeletingPath.Create();
        _excelExporter.Export(source.ToString(), new[] { new { old = "a", other = "b" } });

        using var table = _excelImporter.QueryAsDataTable(source.ToString());
        table.Columns["old"]!.ColumnName = "new";
        table.Columns["new"]!.Caption = "Shown";
        _excelExporter.Export(target.ToString(), table);

        var rows = _excelImporter.Query(target.ToString()).ToList();
        Assert.Equal("Shown", rows[0].A);
        Assert.Equal("other", rows[0].B);
        Assert.Equal("a", rows[1].A);
        Assert.Equal("b", rows[1].B);
    }

    [Fact]
    public async Task ExplicitCaptionSetAfterQueryAsDataTableAsync_StillWinsOverColumnName()
    {
        using var source = AutoDeletingPath.Create();
        using var target = AutoDeletingPath.Create();
        await _excelExporter.ExportAsync(source.ToString(), new[] { new { old = "a", other = "b" } });

        using var table = await _excelImporter.QueryAsDataTableAsync(source.ToString());
        table.Columns["old"]!.ColumnName = "new";
        table.Columns["new"]!.Caption = "Shown";
        await _excelExporter.ExportAsync(target.ToString(), table);

        var rows = _excelImporter.Query(target.ToString()).ToList();
        Assert.Equal("Shown", rows[0].A);
        Assert.Equal("other", rows[0].B);
        Assert.Equal("a", rows[1].A);
        Assert.Equal("b", rows[1].B);
    }
}
