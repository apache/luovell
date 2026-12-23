using MiniExcelLib.Core;

// ReSharper disable once CheckNamespace
namespace MiniExcelLib;

[Obsolete("MiniExcelV2 is retained for compatibility and will stop receiving compatibility releases after the next three Luovell releases. Use Apache.Luovell.Luovell.Excel instead.")]
public static class MiniExcelV2
{
    public static readonly MiniExcelExporterProvider Exporters = new();
    public static readonly MiniExcelImporterProvider Importers = new();
    public static readonly MiniExcelTemplaterProvider Templaters = new();
    public static readonly MiniExcelEditorProvider Editors = new();
}
