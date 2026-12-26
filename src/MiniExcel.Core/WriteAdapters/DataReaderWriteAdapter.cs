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

    public List<MiniExcelColumnMapping> GetColumns() =>
        ColumnMappingsProvider.GetColumnMappingsByOrdinal(_reader.FieldCount, _reader.GetName, _configuration, _configuration.DynamicColumnFirst);

    public IEnumerable<CellWriteInfo[]> GetRows(List<MiniExcelColumnMapping> mappings, CancellationToken cancellationToken = default)
    {
        // Sequential readers require source order even when output indexes are reordered.
        var readOrder = Enumerable.Range(0, mappings.Count).OrderBy(i => mappings[i]?.SourceOrdinal).ToArray();
        while (_reader.Read())
        {
            cancellationToken.ThrowIfCancellationRequested();
            var row = new CellWriteInfo[mappings.Count];
            foreach (var i in readOrder)
            {
                var map = mappings[i];
                var value = map is null ? null : _reader.GetValue(map.SourceOrdinal);
                row[i] = new CellWriteInfo(value, i + 1, map);
            }
            yield return row;
        }
    }
}
