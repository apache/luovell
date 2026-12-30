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
    private List<(int Row, int Delta)>? _tableRowShifts;

    private static IEnumerable<string> GetTablePaths(XElement parts, XDocument relationships, string sheetPath)
    {
        var sheet = new Uri("https://package/" + sheetPath);
        foreach (var rel in relationships.Descendants(PackageRelNs + "Relationship"))
        {
            if ((string?)rel.Attribute("Type") != Schemas.SpreadsheetmlXmlTableRelationship ||
                (string?)rel.Attribute("TargetMode") == "External" ||
                (string?)rel.Attribute("Target") is not { Length: > 0 } target)
                continue;

            var id = (string?)rel.Attribute("Id");
            if (id is null || !parts.Elements(SpreadsheetNs + "tablePart").Any(p => (string?)p.Attribute(SpreadsheetRelNs + "id") == id))
                continue;

            if (Uri.TryCreate(sheet, target, out var part) && part.Scheme == sheet.Scheme && part.Host == sheet.Host)
                yield return part.AbsolutePath.TrimStart('/');
        }
    }

    private static bool UpdateTableRanges(XDocument document, List<(int Row, int Delta)> shifts)
    {
        if (document.Element(SpreadsheetNs + "table") is not { } table)
            return false;

        var changed = UpdateRange(table.Attribute("ref"));
        // The filter excludes the totals row, so map its endpoints independently.
        return UpdateRange(table.Element(SpreadsheetNs + "autoFilter")?.Attribute("ref")) || changed;

        bool UpdateRange(XAttribute? reference)
        {
            if (reference is null)
                return false;

            var cells = reference.Value.Split(':');
            if (cells.Length != 2 || CellRegex.Match(cells[0]) is not { Success: true } start ||
                CellRegex.Match(cells[1]) is not { Success: true } end ||
                !int.TryParse(start.Groups[2].Value, out var first) ||
                !int.TryParse(end.Groups[2].Value, out var last))
                return false;

            var top = first;
            var bottom = last;
            foreach (var (row, delta) in shifts)
            {
                // Repeating the last row extends the range. Only earlier rows move its start.
                if (row < first)
                    top += delta;
                if (row <= last)
                    bottom += delta;
            }

            if (bottom < top || (top == first && bottom == last))
                return false;

            reference.Value = $"{start.Groups[1].Value}{top}:{end.Groups[1].Value}{bottom}";
            return true;
        }
    }
}
