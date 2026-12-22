namespace MiniExcelLib.Csv.Tests.Issues;

// https://github.com/apache/luovell/issues/1152
public class Issue1152Tests
{
    private readonly CsvExporter _csvExporter = MiniExcelV2.Exporters.GetCsvExporter();
    private readonly CsvImporter _csvImporter = MiniExcelV2.Importers.GetCsvImporter();

    [Fact]
    public void RenamedColumnFromQueryAsDataTable_IsExportedWithNewName()
    {
        using var source = AutoDeletingPath.Create(ExcelType.Csv);
        using var target = AutoDeletingPath.Create(ExcelType.Csv);
        _csvExporter.Export(source.ToString(), new[] { new { old = "a", other = "b" } });

        using var table = _csvImporter.QueryAsDataTable(source.ToString());
        table.Columns["old"]!.ColumnName = "new";
        _csvExporter.Export(target.ToString(), table);

        var rows = _csvImporter.Query(target.ToString()).ToList();
        Assert.Equal("new", rows[0].A);
        Assert.Equal("other", rows[0].B);
        Assert.Equal("a", rows[1].A);
        Assert.Equal("b", rows[1].B);
    }

    [Fact]
    public async Task RenamedColumnFromQueryAsDataTableAsync_IsExportedWithNewName()
    {
        using var source = AutoDeletingPath.Create(ExcelType.Csv);
        using var target = AutoDeletingPath.Create(ExcelType.Csv);
        await _csvExporter.ExportAsync(source.ToString(), new[] { new { old = "a", other = "b" } });

        using var table = await _csvImporter.QueryAsDataTableAsync(source.ToString());
        table.Columns["old"]!.ColumnName = "new";
        await _csvExporter.ExportAsync(target.ToString(), table);

        var rows = _csvImporter.Query(target.ToString()).ToList();
        Assert.Equal("new", rows[0].A);
        Assert.Equal("other", rows[0].B);
        Assert.Equal("a", rows[1].A);
        Assert.Equal("b", rows[1].B);
    }

    [Fact]
    public void ExplicitCaptionSetAfterQueryAsDataTable_StillWinsOverColumnName()
    {
        using var source = AutoDeletingPath.Create(ExcelType.Csv);
        using var target = AutoDeletingPath.Create(ExcelType.Csv);
        _csvExporter.Export(source.ToString(), new[] { new { old = "a", other = "b" } });

        using var table = _csvImporter.QueryAsDataTable(source.ToString());
        table.Columns["old"]!.ColumnName = "new";
        table.Columns["new"]!.Caption = "Shown";
        _csvExporter.Export(target.ToString(), table);

        var rows = _csvImporter.Query(target.ToString()).ToList();
        Assert.Equal("Shown", rows[0].A);
        Assert.Equal("other", rows[0].B);
        Assert.Equal("a", rows[1].A);
        Assert.Equal("b", rows[1].B);
    }

    [Fact]
    public async Task ExplicitCaptionSetAfterQueryAsDataTableAsync_StillWinsOverColumnName()
    {
        using var source = AutoDeletingPath.Create(ExcelType.Csv);
        using var target = AutoDeletingPath.Create(ExcelType.Csv);
        await _csvExporter.ExportAsync(source.ToString(), new[] { new { old = "a", other = "b" } });

        using var table = await _csvImporter.QueryAsDataTableAsync(source.ToString());
        table.Columns["old"]!.ColumnName = "new";
        table.Columns["new"]!.Caption = "Shown";
        await _csvExporter.ExportAsync(target.ToString(), table);

        var rows = _csvImporter.Query(target.ToString()).ToList();
        Assert.Equal("Shown", rows[0].A);
        Assert.Equal("other", rows[0].B);
        Assert.Equal("a", rows[1].A);
        Assert.Equal("b", rows[1].B);
    }
}
