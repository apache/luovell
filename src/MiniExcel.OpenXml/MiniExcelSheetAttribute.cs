namespace MiniExcelLib.OpenXml;

[AttributeUsage(AttributeTargets.Class)]
public class MiniExcelSheetAttribute : Attribute
{
    public string? Name { get; set; }
    public SheetState State { get; set; } = SheetState.Visible;
}

public class DynamicExcelSheetAttribute(string key) : MiniExcelSheetAttribute
{
    public string Key { get; set; } = key;

    /// <summary>
    /// Column mappings for this sheet during export. A null value inherits the workbook's
    /// <see cref="MiniExcelBaseConfiguration.DynamicColumns" />. An empty array uses default mappings.
    /// </summary>
    public DynamicExcelColumn[]? DynamicColumns { get; set; }
}
