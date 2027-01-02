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
    private static XElement? CellText(XElement cell) =>
        cell.Element(SpreadsheetNs + "v") ?? cell.Element(SpreadsheetNs + "is")?.Element(SpreadsheetNs + "t");

    // One fill can use the same source on many sheets, or different sources on parametrized sheets.
    private sealed class HorizontalCollection(string name)
    {
        private readonly Dictionary<object, List<object?>> _itemsBySource = new(ReferenceEqualityComparer.Instance);
        public string Name => name;

        public List<object?> GetItems(object? source, int lastColumn, CancellationToken cancellationToken)
        {
            if (source is null)
                return [];
            if (source is DataTable table)
                source = table.Rows;
            if (source is not IEnumerable values || source is string or byte[])
                throw new InvalidDataException($"The horizontal template parameter '{name}' must be a collection.");

            void CheckColumnLimit(int count)
            {
                if (lastColumn + count - 1 > CellReferenceConverter.MaxColumnNumber)
                    throw new InvalidDataException($"Filling '{name}' would exceed Excel's column limit.");
            }

            if (_itemsBySource.TryGetValue(source, out var items))
            {
                CheckColumnLimit(items.Count);
                return items;
            }

            items = [];
            foreach (var item in values)
            {
                cancellationToken.ThrowIfCancellationRequested();
                CheckColumnLimit(items.Count + 1);
                items.Add(item);
            }
            _itemsBySource.Add(source, items);
            return items;
        }
    }

    private static HorizontalFill? ExpandHorizontalCollection(XElement worksheet, IEnumerable<XElement> rows,
        IDictionary<string, object?> inputs, HorizontalCollection? collection, CancellationToken cancellationToken = default)
    {
        if (collection is null || !inputs.TryGetValue(collection.Name, out var source))
            return null;

        var name = collection.Name;
        var column = 0;
        var lastColumn = 0;
        var lastRow = 0;
        var memberPrefix = name + ".";
        var placeholderRows = new HashSet<int>();
        foreach (var row in rows)
        {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (var cell in row.Elements(SpreadsheetNs + "c"))
            {
                if (!CellReferenceConverter.TryParseCellReference((string?)cell.Attribute("r"), out var x, out var y))
                    continue;

                lastColumn = Math.Max(lastColumn, x);
                lastRow = Math.Max(lastRow, y);
                var text = CellText(cell)?.Value;
                if (text is null || !text.Contains("{{"))
                    continue;

                foreach (Match match in IsExpressionRegex.Matches(text))
                {
                    if (match.Value != name && !match.Value.StartsWith(memberPrefix, StringComparison.Ordinal))
                        continue;

                    if (column != 0 && column != x)
                        throw new InvalidDataException($"Place all horizontal placeholders for '{name}' in one column per sheet.");
                    column = x;
                    placeholderRows.Add(y);
                    break;
                }
            }
        }

        if (column == 0)
            return null;

        var items = collection.GetItems(source, lastColumn, cancellationToken);
        var fill = new HorizontalFill(name, column, items, placeholderRows);
        if (items.Count > 1)
        {
            fill.ExpandRanges(worksheet, lastColumn, lastRow);
            foreach (var row in rows)
            {
                cancellationToken.ThrowIfCancellationRequested();
                fill.ExpandRow(row);
            }
        }
        return fill;
    }

    private sealed class HorizontalFill(string name, int column, List<object?> items, HashSet<int> placeholderRows)
    {
        public string Name => name;
        private int ExtraColumns => items.Count - 1;

        public object? Resolve(string? reference, string[] path)
        {
            if (items.Count == 0 || !CellReferenceConverter.TryParseCellReference(reference, out var x, out _))
                return null;

            var item = items[x - column];
            if (path.Length == 2 && item is IDictionary<string, object?> dictionary)
                return dictionary.TryGetValue(path[1], out var member) ? member : null;
            if (path.Length == 2 && item is DataRow row)
                return row[path[1]];
            return TryResolvePropertyPath(item, path, resolveNullParent: true, out var value) ? value : null;
        }

        public void ExpandRow(XElement row)
        {
            row.Attribute("spans")?.Remove();
            foreach (var cell in row.Elements(SpreadsheetNs + "c").ToList())
            {
                if (!CellReferenceConverter.TryParseCellReference((string?)cell.Attribute("r"), out var x, out var y))
                    continue;

                var formula = cell.Element(SpreadsheetNs + "f");
                var text = CellText(cell);
                if (formula is not null)
                    cell.Element(SpreadsheetNs + "v")?.Remove(); // Discard cached results after insertion.
                else if (text?.Value.StartsWith("$=", StringComparison.Ordinal) == true)
                    formula = text;

                if (x > column)
                    cell.SetAttributeValue("r", CellReferenceConverter.GetCellFromCoordinates(x + ExtraColumns, y));

                if (x == column)
                    CopyCells(cell, y, formula, placeholderRows.Contains(y));
                if (formula is not null)
                    formula.Value = ShiftReferences(formula.Value, x == column ? 0 : null);
            }
        }

        private void CopyCells(XElement cell, int row, XElement? formula, bool hasPlaceholder)
        {
            // Static titles and footers contribute only their style to the new columns.
            var repeat = hasPlaceholder || formula is not null;
            var style = cell.Attribute("s");
            if (!repeat && style is null)
                return;

            for (var offset = ExtraColumns; offset > 0; offset--)
            {
                var copy = repeat ? new XElement(cell) : new XElement(cell.Name, style);
                copy.SetAttributeValue("r", CellReferenceConverter.GetCellFromCoordinates(column + offset, row));
                if (formula is not null)
                {
                    var target = copy.Element(SpreadsheetNs + "f") ?? CellText(copy)!;
                    target.Value = ShiftReferences(formula.Value, offset);
                }
                cell.AddAfterSelf(copy);
            }
        }

        public void ExpandRanges(XElement worksheet, int lastColumn, int lastRow)
        {
            if (worksheet.Element(SpreadsheetNs + "dimension")?.Attribute("ref") is { } dimension)
            {
                var range = dimension.Value.Split(':');
                if (CellReferenceConverter.TryParseCellReference(range[^1], out var x, out var y))
                {
                    lastColumn = Math.Max(x, lastColumn);
                    lastRow = Math.Max(y, lastRow);
                }
                dimension.Value = range[0] + ":" + CellReferenceConverter.GetCellFromCoordinates(lastColumn + ExtraColumns, lastRow);
            }
            else
            {
                worksheet.AddFirst(new XElement(SpreadsheetNs + "dimension",
                    new XAttribute("ref", "A1:" + CellReferenceConverter.GetCellFromCoordinates(lastColumn + ExtraColumns, lastRow))));
            }

            foreach (var col in worksheet.Elements(SpreadsheetNs + "cols").Elements(SpreadsheetNs + "col").ToList())
            {
                var min = (int)col.Attribute("min")!;
                var max = (int)col.Attribute("max")!;
                if (min > column)
                    min += ExtraColumns;
                if (min > CellReferenceConverter.MaxColumnNumber)
                    col.Remove();
                else if (max >= column)
                {
                    col.SetAttributeValue("min", min);
                    col.SetAttributeValue("max", Math.Min(max + ExtraColumns, CellReferenceConverter.MaxColumnNumber));
                }
            }

            foreach (var merge in worksheet.Elements(SpreadsheetNs + "mergeCells").Elements(SpreadsheetNs + "mergeCell").ToList())
            {
                var range = new XMergeCell(merge);
                // Only a vertical merge anchored at a repeated value belongs to each item.
                if (range.Width != 1 || range.Height == 1 || range.X1 + 1 != column || !placeholderRows.Contains(range.Y1))
                {
                    ShiftRange(merge.Attribute("ref"));
                    continue;
                }

                for (var offset = ExtraColumns; offset > 0; offset--)
                {
                    var letters = CellReferenceConverter.GetAlphabeticalIndex(range.X1 + offset);
                    merge.AddAfterSelf(new XElement(merge.Name, new XAttribute("ref", $"{letters}{range.Y1}:{letters}{range.Y2}")));
                }
            }

            ShiftRange(worksheet.Element(SpreadsheetNs + "autoFilter")?.Attribute("ref"));
            foreach (var format in worksheet.Elements(SpreadsheetNs + "conditionalFormatting"))
                ShiftRange(format.Attribute("sqref"));
        }

        private void ShiftRange(XAttribute? range)
        {
            if (range is not null)
                range.Value = ShiftReferences(range.Value, null);
        }

        // Skip quoted literals, qualified references, structured references and template expressions.
        private const string Address = @"\$?[a-zA-Z]{1,3}\$?(?:[1-9][0-9]{0,6}|\{\{\$rowindex\}\})";
        private static readonly Regex References = new(
            @"""(?:[^""]|"""")*""|\[[^\]]*\]|\{\{.*?\}\}|(?:'(?:[^']|'')*'|[\w.]+)!" + Address + "(?::" + Address + ")?" +
            @"|(?<![\w.!$])(?<cell>" + Address + @")(?![\w.(])", RegexOptions.Compiled);

        private string ShiftReferences(string expression, int? copyOffset)
        {
            return References.Replace(expression, match =>
            {
                if (!match.Groups["cell"].Success)
                    return match.Value;

                var reference = match.Value;
                var address = reference.Replace("{{$rowindex}}", "1").Replace("$", "");
                if (!CellReferenceConverter.TryParseCellReference(address, out var x, out _))
                    return reference;

                // Insertion moves even absolute references. Copying moves only relative columns.
                // Outside the repeated column, a range ending there includes all generated columns.
                var absolute = reference[0] == '$';
                var rangeEnd = match.Index > 0 && expression[match.Index - 1] == ':';
                var shift = x > column || (copyOffset is null && rangeEnd && x == column) ? ExtraColumns : 0;
                if (!absolute)
                    shift += copyOffset ?? 0;
                if (shift == 0)
                    return reference;

                var rowStart = absolute ? 1 : 0;
                while (char.IsLetter(reference[rowStart]))
                    rowStart++;
                return (absolute ? "$" : "") + CellReferenceConverter.GetAlphabeticalIndex(x + shift - 1) + reference[rowStart..];
            });
        }
    }
}
