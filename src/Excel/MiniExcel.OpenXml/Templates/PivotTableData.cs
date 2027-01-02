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

internal sealed class PivotTableData
{
    private static readonly XNamespace Main = Schemas.SpreadsheetmlXmlMain;
    private readonly List<string> _labels = [];
    private readonly List<double> _sums = [];
    private readonly List<(int Index, double Value)> _records = [];
    private string _rowField = string.Empty;
    private string _valueField = string.Empty;
    private string Caption => $"Sum of {_valueField}";

    internal PivotTableData(XElement source, string range, CancellationToken cancellationToken = default)
    {
        var ends = range?.Split(':');
        if (ends is not { Length: 2 } ||
            !CellReferenceConverter.TryParseCellReference(ends[0], out var left, out var top) ||
            !CellReferenceConverter.TryParseCellReference(ends[1], out var right, out var bottom) ||
            right != left + 1 || bottom <= top)
            throw new ArgumentException("The pivot source must span two columns, a header and at least one data row.", nameof(range));

        var indices = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var expected = top;
        foreach (var row in source.Elements(Main + "row"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            var number = (int)row.Attribute("r")!;
            if (number < top || number > bottom)
                continue;
            if (number != expected++)
                throw new ArgumentException($"Missing row in pivot source '{range}'.");

            XElement? label = null;
            XElement? amount = null;
            foreach (var cell in row.Elements(Main + "c"))
            {
                if (!CellReferenceConverter.TryParseCellReference((string?)cell.Attribute("r"), out var column, out _))
                    continue;
                if (column == left)
                    label = cell;
                if (column == right)
                    amount = cell;
            }

            var text = ReadText(label, number);
            if (number == top)
            {
                _rowField = text;
                _valueField = ReadText(amount, number);
                if (string.Equals(_rowField, _valueField, StringComparison.OrdinalIgnoreCase))
                    throw new ArgumentException("Pivot source headers must be distinct.");
                continue;
            }

            if (amount is null || amount.Element(Main + "f") is not null ||
                (string?)amount.Attribute("t") is not (null or "n") ||
                !double.TryParse(amount.Element(Main + "v")?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ||
                double.IsNaN(value) || double.IsInfinity(value))
                throw new ArgumentException($"Expected a numeric pivot value in row {number}.");

            if (!indices.TryGetValue(text, out var index))
            {
                index = _labels.Count;
                indices.Add(text, index);
                _labels.Add(text);
                _sums.Add(0);
            }
            _sums[index] += value;
            _records.Add((index, value));
        }
        if (expected != bottom + 1)
            throw new ArgumentException($"Pivot source '{range}' extends beyond the filled rows.");
    }

    private static string ReadText(XElement? cell, int row)
    {
        // The templater has already converted shared strings to inline strings.
        var text = cell?.Element(Main + "is")?.Value;
        if (string.IsNullOrWhiteSpace(text))
            throw new ArgumentException($"Expected a text header or pivot row label in row {row}.");
        return text!;
    }

    internal XDocument CacheDefinition(string sheet, string range)
    {
        var labels = new XElement(Main + "sharedItems", new XAttribute("count", _labels.Count),
            _labels.Select(label => new XElement(Main + "s", new XAttribute("v", label))));
        var numbers = new XElement(Main + "sharedItems", new XAttribute("containsString", 0),
            new XAttribute("containsSemiMixedTypes", 0), new XAttribute("containsNumber", 1),
            new XAttribute("minValue", _records.Min(record => record.Value)),
            new XAttribute("maxValue", _records.Max(record => record.Value)));
        XNamespace rel = Schemas.SpreadsheetmlXmlRelationships;
        return new XDocument(new XElement(Main + "pivotCacheDefinition",
            new XAttribute(XNamespace.Xmlns + "r", rel), new XAttribute(rel + "id", "rId1"),
            new XAttribute("saveData", 1), new XAttribute("refreshOnLoad", 1),
            new XAttribute("recordCount", _records.Count), new XAttribute("createdVersion", 6),
            new XAttribute("refreshedVersion", 6), new XAttribute("minRefreshableVersion", 3),
            new XElement(Main + "cacheSource", new XAttribute("type", "worksheet"),
                new XElement(Main + "worksheetSource", new XAttribute("ref", range), new XAttribute("sheet", sheet))),
            new XElement(Main + "cacheFields", new XAttribute("count", 2),
                new XElement(Main + "cacheField", new XAttribute("name", _rowField), labels),
                new XElement(Main + "cacheField", new XAttribute("name", _valueField), numbers))));
    }

    internal XDocument CacheRecords() => new(new XElement(Main + "pivotCacheRecords",
        new XAttribute("count", _records.Count),
        _records.Select(record => new XElement(Main + "r",
            new XElement(Main + "x", new XAttribute("v", record.Index)),
            new XElement(Main + "n", new XAttribute("v", record.Value))))));

    internal XDocument TableDefinition(string location)
    {
        var items = new XElement(Main + "items", new XAttribute("count", _labels.Count + 1));
        var rows = new XElement(Main + "rowItems", new XAttribute("count", _labels.Count + 1));
        for (var i = 0; i < _labels.Count; i++)
        {
            items.Add(new XElement(Main + "item", new XAttribute("x", i)));
            rows.Add(new XElement(Main + "i", new XElement(Main + "x", new XAttribute("v", i))));
        }
        items.Add(new XElement(Main + "item", new XAttribute("t", "default")));
        rows.Add(new XElement(Main + "i", new XAttribute("t", "grand"), new XElement(Main + "x")));

        return new XDocument(new XElement(Main + "pivotTableDefinition",
            new XAttribute("name", "PivotTable1"), new XAttribute("cacheId", 1), new XAttribute("dataCaption", "Values"),
            new XAttribute("createdVersion", 6), new XAttribute("updatedVersion", 6), new XAttribute("minRefreshableVersion", 3),
            new XElement(Main + "location", new XAttribute("ref", location), new XAttribute("firstHeaderRow", 1),
                new XAttribute("firstDataRow", 1), new XAttribute("firstDataCol", 1)),
            new XElement(Main + "pivotFields", new XAttribute("count", 2),
                new XElement(Main + "pivotField", new XAttribute("axis", "axisRow"), new XAttribute("showAll", 0), items),
                new XElement(Main + "pivotField", new XAttribute("dataField", 1), new XAttribute("showAll", 0))),
            new XElement(Main + "rowFields", new XAttribute("count", 1), new XElement(Main + "field", new XAttribute("x", 0))),
            rows,
            new XElement(Main + "colItems", new XAttribute("count", 1),
                new XElement(Main + "i", new XAttribute("t", "data"), new XElement(Main + "x"))),
            new XElement(Main + "dataFields", new XAttribute("count", 1),
                new XElement(Main + "dataField", new XAttribute("name", Caption), new XAttribute("fld", 1), new XAttribute("subtotal", "sum"))),
            new XElement(Main + "pivotTableStyleInfo", new XAttribute("name", "PivotStyleLight16"),
                new XAttribute("showRowHeaders", 1), new XAttribute("showColHeaders", 1))));
    }

    internal string WriteReport(XElement sheet, string destination, CancellationToken cancellationToken = default)
    {
        if (!CellReferenceConverter.TryParseCellReference(destination, out var left, out var top) ||
            left >= CellReferenceConverter.MaxColumnNumber || top + _labels.Count + 1 > CellReferenceConverter.MaxRowNumber)
            throw new ArgumentException($"The pivot table cannot fit at '{destination}'.");

        var bottom = top + _labels.Count + 1;
        foreach (var merge in sheet.Descendants(Main + "mergeCell"))
        {
            var ends = merge.Attribute("ref")!.Value.Split(':');
            if (CellReferenceConverter.TryParseCellReference(ends[0], out var x1, out var y1) &&
                CellReferenceConverter.TryParseCellReference(ends[ends.Length - 1], out var x2, out var y2) &&
                x1 <= left + 1 && x2 >= left && y1 <= bottom && y2 >= top)
                throw new ArgumentException("Pivot destination overlaps merged cells.");
        }

        var data = sheet.Element(Main + "sheetData")!;
        var next = data.Elements(Main + "row").FirstOrDefault(row => (int)row.Attribute("r")! >= top);
        for (var number = top; number <= bottom; number++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            XElement row;
            if (next is not null && (int)next.Attribute("r")! == number)
            {
                row = next;
                next = row.ElementsAfterSelf(Main + "row").FirstOrDefault();
            }
            else
            {
                row = new XElement(Main + "row", new XAttribute("r", number));
                if (next is null)
                    data.Add(row);
                else
                    next.AddBeforeSelf(row);
            }

            var label = number == top ? _rowField : number == bottom ? "Grand Total" : _labels[number - top - 1];
            var first = TextCell(left, number, label);
            var second = number == top ? TextCell(left + 1, number, Caption) :
                new XElement(Main + "c", new XAttribute("r", CellReferenceConverter.GetCellFromCoordinates(left + 1, number)),
                    new XElement(Main + "v", number == bottom ? _sums.Sum() : _sums[number - top - 1]));
            InsertCells(row, left, first, second);
        }

        // The existing dimension may exclude the report. Excel derives it from sheetData when omitted.
        sheet.Element(Main + "dimension")?.Remove();
        return $"{CellReferenceConverter.GetCellFromCoordinates(left, top)}:{CellReferenceConverter.GetCellFromCoordinates(left + 1, bottom)}";
    }

    private static XElement TextCell(int column, int row, string text) => new(Main + "c",
        new XAttribute("r", CellReferenceConverter.GetCellFromCoordinates(column, row)), new XAttribute("t", "inlineStr"),
        new XElement(Main + "is", new XElement(Main + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text)));

    private static void InsertCells(XElement row, int left, XElement first, XElement second)
    {
        foreach (var cell in row.Elements())
        {
            if (cell.Name == Main + "c" && CellReferenceConverter.TryParseCellReference((string?)cell.Attribute("r"), out var column, out _))
            {
                if (column < left)
                    continue;
                if (column <= left + 1)
                    throw new ArgumentException($"Pivot destination overlaps cell {cell.Attribute("r")!.Value}.");
            }
            cell.AddBeforeSelf(first, second);
            return;
        }
        row.Add(first, second);
    }
}
