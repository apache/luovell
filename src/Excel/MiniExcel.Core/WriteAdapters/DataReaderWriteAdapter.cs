// Licensed to the Apache Software Foundation (ASF) under one
// or more contributor license agreements.  See the NOTICE file
// distributed with this work for additional information
// regarding copyright ownership.  The ASF licenses this file
// to you under the Apache License, Version 2.0 (the
// "License"); you may not use this file except in compliance
// with the License.  You may obtain a copy of the License at
//
//   http://www.apache.org/licenses/LICENSE-2.0
//
// Unless required by applicable law or agreed to in writing,
// software distributed under the License is distributed on an
// "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY
// KIND, either express or implied.  See the License for the
// specific language governing permissions and limitations
// under the License.

namespace Apache.Luovell.Core.WriteAdapters;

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
