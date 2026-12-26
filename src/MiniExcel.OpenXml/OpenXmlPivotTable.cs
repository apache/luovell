namespace MiniExcelLib.OpenXml;

/// <summary>Groups the first column of a filled template range and sums the second column.</summary>
public sealed class OpenXmlPivotTable
{
    /// <summary>Name of the worksheet containing the filled data.</summary>
    public string SourceSheet { get; set; } = string.Empty;

    /// <summary>Two-column A1 range including the header row, for example A1:B4.</summary>
    public string SourceRange { get; set; } = string.Empty;

    /// <summary>Report worksheet name. Defaults to the source worksheet. A missing destination sheet is created.</summary>
    public string? DestinationSheet { get; set; }

    /// <summary>Top-left cell of the report, for example D2.</summary>
    public string DestinationCell { get; set; } = string.Empty;
}
