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

namespace Apache.Luovell.OpenXml.Templates;

internal partial class OpenXmlTemplate
{
    // Each root keeps its own schema, so a.Name and b.Name can have different types.
    private sealed class RowCollection
    {
        public string Name { get; }
        public string Prefix { get; }
        public IEnumerable Items { get; }
        public int Count { get; }
        public object? Item { get; set; }
        public bool IsDictionary { get; }
        private Dictionary<string, MemberInfo> PropsMap { get; } = [];
        public List<(string Name, string Key, MemberInfo Member)> Bindings { get; } = [];
        private IList? _indexed;

        public RowCollection(string name, object source, CancellationToken cancellationToken)
        {
            Name = name;
            Prefix = name + ".";
            if (source is DataTable table)
            {
                Items = table.Rows.Cast<object>().ToList();
                Count = table.Rows.Count;
                foreach (DataColumn column in table.Columns)
                    PropsMap[column.ColumnName] = new MemberInfo { UnderlyingMemberType = column.DataType };
            }
            else
            {
                Items = (IEnumerable)source;
                // Buffer potentially single-use iterators during schema discovery for later rendering.
                // The buffer stores references. If an iterator updates and yields the same object
                // or dictionary for each row, every row will render its final values.
                List<object?>? buffered = source is ICollection or IReadOnlyCollection<object> ? null : [];
                Type? itemType = null;
                foreach (var item in Items)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    buffered?.Add(item);
                    Count++;
                    if (item is null)
                        continue;

                    itemType ??= item.GetType();
                    if (item is IDictionary<string, object?> dictionary)
                    {
                        IsDictionary = true;
                        CollectDictionaryKeys(PropsMap, dictionary);
                    }
                }

                if (buffered is not null)
                    Items = buffered;

                if (!IsDictionary && itemType is not null)
                {
                    const BindingFlags flags = BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static;
                    foreach (var property in itemType.GetProperties(flags))
                    {
                        if (!property.CanRead || property.GetIndexParameters().Length != 0)
                            continue;
                        PropsMap[property.Name] = new MemberInfo
                        {
                            PropertyInfo = property,
                            UnderlyingMemberType = Nullable.GetUnderlyingType(property.PropertyType) ?? property.PropertyType
                        };
                    }

                    foreach (var field in itemType.GetFields(flags))
                    {
                        if (!PropsMap.ContainsKey(field.Name))
                            PropsMap[field.Name] = new MemberInfo
                            {
                                FieldInfo = field,
                                UnderlyingMemberType = Nullable.GetUnderlyingType(field.FieldType) ?? field.FieldType
                            };
                    }
                }
            }
        }

        public Type? GetMemberType(string[] path)
        {
            if (path.Length < 2 || !PropsMap.TryGetValue(path[1], out var member))
                return null;
            var type = member.UnderlyingMemberType;
            for (var i = 2; type is not null && i < path.Length; i++)
            {
                type = type.GetProperty(path[i])?.PropertyType ?? type.GetField(path[i])?.FieldType;
                if (type is not null)
                    type = Nullable.GetUnderlyingType(type) ?? type;
            }

            // A dotted dictionary key can override a numeric nested member with text.
            if (IsDictionary && path.Length > 2 && type is not null &&
                PropsMap.TryGetValue(string.Join(".", path, 1, path.Length - 1), out var direct) &&
                direct.UnderlyingMemberType is { } directType)
                return GetCommonType(type, directType);
            return type;
        }

        public object? ReadMember(string name, MemberInfo? member = null)
        {
            if (Item is null)
                return null;
            if (Item is IDictionary<string, object?> dictionary)
                return dictionary.TryGetValue(name, out var value) ? value : null;
            if (Item is DataRow dataRow)
                return dataRow[name];
            member ??= PropsMap[name];
            return member.PropertyInfo is { } property ? property.GetValue(Item) : member.FieldInfo!.GetValue(Item);
        }

        public void BindFields(XRowInfo row)
        {
            foreach (var (name, member) in PropsMap)
            {
                var key = Prefix + name;
                if (row.RequestedKeys.Contains(key) || row.Parents.Contains(key))
                    Bindings.Add((name, key, member));
            }
        }

        public object? ItemAt(int index)
        {
            if (index >= Count)
                return null;

            _indexed ??= Items as IList ?? Items.Cast<object?>().ToList();
            return _indexed[index];
        }
    }

    private sealed class XRowInfo(XElement row)
    {
        public XElement Row { get; } = row;
        public int OriginalRowIndex { get; } = (int?)row.Attribute("r") ??
            throw new NotSupportedException("The format of the chosen template is not currently supported.");
        public List<TemplateCell> Cells { get; } = [];
        public SpecialCellType SpecialCellType { get; private set; }
        public int RowHeight { get; set; } = 1;
        public List<XMergeCell>? RowMercells { get; set; }

        // A present null represents a database/CLR null. A missing key and an explicit "" are distinct.
        public Dictionary<string, string?> Values { get; } = [];
        private readonly List<(XObject Node, TemplateText Text)> _markup = [];

        public HashSet<string>? MissingParameters { get; set; }

        public List<RowCollection> Collections { get; } = [];
        public int ItemCount { get; private set; }
        public int GroupSize { get; set; }
        public RowCollection? Primary { get; private set; }
        public HashSet<string> RequestedKeys { get; } = [];
        public HashSet<string> Parents { get; } = [];

        public RowCollection BindCollection(string name, object source, CancellationToken cancellationToken)
        {
            foreach (var existing in Collections)
                if (existing.Name == name)
                    return existing;

            var binding = new RowCollection(name, source, cancellationToken);
            Collections.Add(binding);
            // Unqualified conditions continue to use the first non-empty collection.
            if (Primary is null || Primary.Count == 0)
                Primary = binding;
            ItemCount = Math.Max(ItemCount, binding.Count);
            return binding;
        }

        public IEnumerable<int> SelectItems(int? groupIndex)
        {
            // Keep the single-collection path sequential, including for non-indexed inputs.
            if (groupIndex is null && Collections.Count == 1)
            {
                var source = Collections[0];
                var index = 0;
                foreach (var item in source.Items)
                {
                    source.Item = item;
                    yield return index++;
                }
                yield break;
            }

            var count = groupIndex.HasValue ? 1 : ItemCount;
            for (var i = 0; i < count; i++)
            {
                foreach (var source in Collections)
                    source.Item = source.ItemAt(groupIndex ?? i);
                yield return i;
            }
        }

        public string? Resolve(string key)
        {
            if (MissingParameters?.Contains(key) == true)
                throw new KeyNotFoundException($"The parameter '{key.Split('.')[0]}' was not found.");
            if (Values.TryGetValue(key, out var text))
                return text;
            if (Collections.Count == 0)
                return "{{" + key + "}}";

            // A null item or parent implies null descendants. An exact dotted key always wins.
            foreach (var source in Collections)
                if (source.Item is null && key.StartsWith(source.Prefix, StringComparison.Ordinal))
                    return null;

            for (int dot = key.LastIndexOf('.'), first = key.IndexOf('.'); dot > first; dot = key.LastIndexOf('.', dot - 1))
            {
                if (Values.TryGetValue(key.Substring(0, dot), out var parent))
                    return parent is null ? null : string.Empty;
            }

            return string.Empty;
        }

        public void BindMarkup()
        {
            foreach (var cell in Cells)
            {
                SpecialCellType = cell.ControlText switch
                {
                    "@group" => SpecialCellType.Group,
                    "@endgroup" => SpecialCellType.Endgroup,
                    "@merge" or "@endmerge" => SpecialCellType.Merge,
                    string s when s.StartsWith("@header{{", StringComparison.Ordinal) => SpecialCellType.Header,
                    _ => SpecialCellType.None
                };
                if (SpecialCellType != SpecialCellType.None)
                    break;
            }

            // Attributes, formulas, comments and processing instructions are independent of the
            // displayed value. They cannot contribute to its blank state or start a collection.
            foreach (var attribute in Row.DescendantsAndSelf().Attributes())
            {
                if (!attribute.IsNamespaceDeclaration && attribute.Value.Contains("{{"))
                    _markup.Add((attribute, new TemplateText(attribute.Value)));
            }
            foreach (var node in Row.DescendantNodes())
            {
                var source = node switch
                {
                    XComment comment => comment.Value,
                    XProcessingInstruction pi => pi.Data,
                    XText text when text.Parent?.Name == SpreadsheetNs + "f" => text.Value,
                    _ => null
                };
                if (source?.Contains("{{") == true)
                    _markup.Add((node, new TemplateText(source)));
            }

            if (Collections.Count == 0)
                return;

            // Bind only the members referenced by this row, in source order. A dotted dictionary
            // key and a nested object can both supply the same placeholder.
            foreach (var key in Cells.SelectMany(c => c.Keys).Concat(_markup.SelectMany(m => m.Text.Keys)))
            {
                RequestedKeys.Add(key);
                for (int dot = key.LastIndexOf('.'), first = key.IndexOf('.'); dot > first; dot = key.LastIndexOf('.', dot - 1))
                    Parents.Add(key.Substring(0, dot));
            }

            foreach (var source in Collections)
                source.BindFields(this);
        }

        public void Render(int rowIndex, bool first, int start, int end, List<string> formulaRefs)
        {
            var index = rowIndex.ToString(CultureInfo.InvariantCulture);
            Row.SetAttributeValue("r", index);
            Values["$rowindex"] = index;
            Values["$enumrowstart"] = start.ToString(CultureInfo.InvariantCulture);
            Values["$enumrowend"] = end.ToString(CultureInfo.InvariantCulture);
            // Render markup before converting a rich string to a blank, number or formula.
            foreach (var (node, text) in _markup)
            {
                var value = text.Render(this, null) ?? "";
                switch (node)
                {
                    case XAttribute attribute:
                        attribute.Value = value;
                        break;
                    case XText formula:
                        formula.Value = value;
                        break;
                    case XComment comment:
                        if (value.Contains("--") || value.EndsWith("-", StringComparison.Ordinal))
                            throw new XmlException("A template replacement produced an invalid XML comment.");
                        comment.Value = value;
                        break;
                    case XProcessingInstruction pi:
                        pi.Data = value;
                        break;
                }
            }

            foreach (var cell in Cells)
                cell.Render(this, index, first, formulaRefs);
        }
    }

    private void FillItemValues(XRowInfo row, RowCollection source, bool isHeaderRow, ref string currentHeader)
    {
        foreach (var (name, key, member) in source.Bindings)
        {
            object? value;
            if (source.Item is IDictionary<string, object?> dictionary)
            {
                if (!dictionary.TryGetValue(name, out value))
                    continue;
            }
            else
            {
                value = source.ReadMember(name, member);
            }

            if (value is null or DBNull)
            {
                // A null dictionary entry must not overwrite an already resolved nested member.
                if (!row.Values.ContainsKey(key))
                    row.Values[key] = null;
                continue;
            }

            // Mixed dictionary columns use text booleans, homogeneous ones use 1/0.
            var type = source.IsDictionary && value is bool ? member.UnderlyingMemberType ?? typeof(object) : value.GetType();
            var formatted = GetFormattedValueWithImages(member.PropertyInfo, value, type);
            row.Values[key] = formatted;
            if (row.Parents.Contains(key))
                FillNestedValues(row, key, value, member.PropertyInfo, 0, new HashSet<object>(ReferenceEqualityComparer.Instance));

            if (isHeaderRow && row.Cells.Any(cell => cell.Keys.Any(placeholder =>
                placeholder == key || (placeholder.StartsWith(key + ".", StringComparison.Ordinal) && row.Values.ContainsKey(placeholder)))))
                currentHeader += formatted;
        }
    }

    /// <summary>
    /// Walks the remaining segments of a dotted placeholder expression from an already resolved root
    /// value, so that nested scalars (e.g. {{Company.Logo}}) can be resolved. Index 0 is the root
    /// property, which is the <paramref name="root"/> value itself.
    /// </summary>
    private static bool TryResolvePropertyPath(object? root, string[] segments, bool resolveNullParent, out object? value)
    {
        value = root;
        for (var i = 1; i < segments.Length; i++)
        {
            if (value is null or DBNull)
                return resolveNullParent;

            var type = value.GetType();
            var property = type.GetProperty(segments[i], BindingFlags.Public | BindingFlags.Instance);
            if (property is { CanRead: true } && property.GetIndexParameters().Length == 0)
            {
                value = property.GetValue(value);
                continue;
            }

            var field = type.GetField(segments[i], BindingFlags.Public | BindingFlags.Instance);
            if (field is not null)
            {
                value = field.GetValue(value);
                continue;
            }

            value = null;
            return false;
        }

        return true;
    }

    private void BindScalar(TemplateCell cell, string key, string[] path, object? root)
    {
        if (!TryResolvePropertyPath(root, path, cell.PlaceholdersOnly, out var value))
            return;

        if (value is null or DBNull)
        {
            cell.Scalars[key] = null;
            return;
        }

        var text = GetImageMarker(value) ?? (value switch
        {
            DateTime date => date.ToString("yyyy-MM-dd HH:mm:ss", _configuration.Culture),
            IFormattable number when TypeHelper.IsNumericType(value.GetType()) =>
                number.ToString(null, CultureInfo.InvariantCulture),
            _ => value.ToString() ?? ""
        });

        // Do not parse exponent notation as decimal: 1E-30 would underflow to 0.
        const NumberStyles styles = NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite |
            NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint;
        if (cell.WholeKey == key && value is not string)
        {
            if (decimal.TryParse(text, styles, CultureInfo.InvariantCulture, out var number))
            {
                cell.SetType(typeof(decimal));
                text = number.ToString(CultureInfo.InvariantCulture);
            }
            else if (value is bool flag)
            {
                cell.SetType(typeof(bool));
                text = flag ? "1" : "0";
            }
        }

        cell.Scalars[key] = XmlHelper.EncodeString(text);
    }
}
