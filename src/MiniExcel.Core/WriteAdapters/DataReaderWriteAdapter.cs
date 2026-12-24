namespace MiniExcelLib.Core.WriteAdapters;

internal class DataReaderWriteAdapter(IDataReader reader, MiniExcelBaseConfiguration configuration) : IMiniExcelWriteAdapter
{
    private readonly IDataReader _reader = reader;
    private readonly MiniExcelBaseConfiguration _configuration = configuration;

    public bool TryGetKnownCount(out int count)
    {
        count = 0;
        return false;
    }

    public List<MiniExcelColumnMapping> GetColumns()
    {
        var mappings = new List<MiniExcelColumnMapping>();
        for (var i = 0; i < _reader.FieldCount; i++)
        {
            var columnName = _reader.GetName(i);
            if (!_configuration.DynamicColumnFirst || 
                _configuration.DynamicColumns?.Any(d => string.Equals(d.Key, columnName, StringComparison.OrdinalIgnoreCase)) is true)
            {
                var map = ColumnMappingsProvider.GetColumnMappingFromDynamicConfiguration(columnName, _configuration);
                map.SourceOrdinal = i;
                mappings.Add(map);
            }
        }
        return mappings;
    }

    public IEnumerable<CellWriteInfo[]> GetRows(List<MiniExcelColumnMapping> mappings, CancellationToken cancellationToken = default)
    {
        while (_reader.Read())
        {
            cancellationToken.ThrowIfCancellationRequested();
            yield return GetRowValues(mappings);
        }
    }

    private CellWriteInfo[] GetRowValues(List<MiniExcelColumnMapping> mappings)
    {
        var result = new List<CellWriteInfo>(mappings.Count);
        foreach (var map in mappings)
        {
            if (map is { ExcelIgnoreColumn: true })
                continue;

            var value = map is null ? null : _reader.GetValue(map.SourceOrdinal);
            result.Add(new CellWriteInfo(value, result.Count + 1, map));
        }
        return result.ToArray();
    }
}
