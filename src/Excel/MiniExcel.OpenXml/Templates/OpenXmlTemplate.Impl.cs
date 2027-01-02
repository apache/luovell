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
    private static readonly XNamespace SpreadsheetNs = Schemas.SpreadsheetmlXmlMain;

    // Captures the column letters and row number separately.
    private const string CellPattern = "([A-Z]+)([0-9]+)";

    // Match decoded text only. A lone '}' can be part of a key, and a placeholder cannot span lines.
    private const string TemplatePattern = @"\{\{([^\n}]*(?:\}(?!\})[^\n}]*)*)\}\}";

#if NET
    [GeneratedRegex(CellPattern)] private static partial Regex CellRegexImpl();
    private static readonly Regex CellRegex = CellRegexImpl();
    [GeneratedRegex(TemplatePattern)] private static partial Regex TemplateRegexImpl();
    private static readonly Regex TemplateRegex = TemplateRegexImpl();
#else
    private static readonly Regex CellRegex = new(CellPattern, RegexOptions.Compiled);
    private static readonly Regex TemplateRegex = new(TemplatePattern, RegexOptions.Compiled);
#endif

    private readonly List<XRowInfo> _xRowInfos = [];
    private readonly Dictionary<string, XMergeCell> _xMergeCellInfos = [];
    private readonly List<XMergeCell> _newXMergeCellInfos = [];
    private readonly List<string> _calcChainCellRefs = [];
    private readonly Dictionary<PropertyInfo, string> _dateFormats = [];

    [CreateSyncVersion]
    private async Task GenerateSheetByUpdateModeAsync(ZipArchiveEntry sheetZipEntry, Stream stream, Stream sheetStream,
        TemplateSharedStrings sharedStrings, CancellationToken cancellationToken)
    {
        var doc = await XDocument.LoadAsync(sheetStream, LoadOptions.None, cancellationToken).ConfigureAwait(false);
        await sheetStream.DisposeAsync().ConfigureAwait(false);

        // we can't update ZipArchiveEntry directly, so we delete the original entry and recreate it
        sheetZipEntry.Delete();

        await GenerateSheetAsync(stream, GetWorksheet(doc), new Dictionary<string, object?>(), sharedStrings,
            mergeCells: true, cancellationToken).ConfigureAwait(false);
    }

    [CreateSyncVersion]
    private async Task GenerateSheetByCreateModeAsync(ZipArchiveEntry templateSheetZipEntry, Stream outputZipSheetEntryStream,
        IDictionary<string, object?> inputMaps, TemplateSharedStrings sharedStrings, CancellationToken cancellationToken)
    {
        var newTemplateStream = await templateSheetZipEntry.OpenAsync(cancellationToken).ConfigureAwait(false);
        await using var disposableNewTemplateStream = newTemplateStream.ConfigureAwait(false);
        var doc = await XDocument.LoadAsync(newTemplateStream, LoadOptions.None, cancellationToken).ConfigureAwait(false);

        var worksheet = GetWorksheet(doc);
        var prefix = worksheet.GetPrefixOfNamespace(SpreadsheetNs);
        if (!string.IsNullOrEmpty(prefix) && (worksheet.Attribute("xmlns") is not { } ns || ns.Value == SpreadsheetNs.NamespaceName))
        {
            // Keep the prefix if the worksheet reserves the default namespace for extensions.
            worksheet.Attribute(XNamespace.Xmlns + prefix)?.Remove();
        }

        await GenerateSheetAsync(outputZipSheetEntryStream, worksheet, inputMaps, sharedStrings,
            mergeCells: false, cancellationToken).ConfigureAwait(false);
    }

    private static XElement GetWorksheet(XDocument doc) => doc.Element(SpreadsheetNs + "worksheet")
        ?? throw new InvalidDataException("The template is missing its worksheet element.");

    [CreateSyncVersion]
    private async Task GenerateSheetAsync(Stream stream, XElement worksheet, IDictionary<string, object?> inputMaps,
        TemplateSharedStrings sharedStrings, bool mergeCells, CancellationToken cancellationToken)
    {
        var sheetData = worksheet.Element(SpreadsheetNs + "sheetData")
            ?? throw new InvalidDataException("The template worksheet is missing its sheetData element.");
        var rows = sheetData.Elements(SpreadsheetNs + "row");
        FillMissingReferences(rows);

        InjectSharedStrings(sharedStrings, rows);
        GetMergeCells(worksheet);
        AddMissingMergeAnchorCells(sheetData);
        UpdateDimensionAndGetRowsInfo(inputMaps, worksheet, rows, cancellationToken);

        using var output = new SheetWriter(stream);
        await WriteSheetXmlAsync(output, worksheet, sheetData, mergeCells, cancellationToken).ConfigureAwait(false);
        await output.FlushAsync(cancellationToken).ConfigureAwait(false);
        ReleaseSheetImageState();
    }

    // "r" is optional on rows and cells (ECMA-376 18.3.1.73, 18.3.1.4); without it they follow the previous one,
    // which is also how OpenXmlReader reads them. The rest of the template code keys on "r", so fill it in first.
    private static void FillMissingReferences(IEnumerable<XElement> rows)
    {
        var rowIndex = 0;
        foreach (var row in rows)
        {
            if (row.Attribute("r") is not { } rowReference)
            {
                rowIndex++;
                row.SetAttributeValue("r", rowIndex.ToString());
            }
            else if (int.TryParse(rowReference.Value, out var explicitRowIndex))
            {
                rowIndex = explicitRowIndex;
            }

            var columnIndex = 0;
            foreach (var cell in row.Elements(SpreadsheetNs + "c"))
            {
                if (cell.Attribute("r") is not { } cellReference)
                {
                    columnIndex++;
                    cell.SetAttributeValue("r", CellReferenceConverter.GetCellFromCoordinates(columnIndex, rowIndex));
                }
                else if (CellReferenceConverter.TryParseCellReference(cellReference.Value, out var explicitColumnIndex, out _))
                {
                    columnIndex = explicitColumnIndex;
                }
            }
        }
    }

    private void GetMergeCells(XElement worksheet)
    {
        if (worksheet.Element(SpreadsheetNs + "mergeCells") is not { } mergeCells)
            return;

        var newMergeCells = new XElement(mergeCells);
        mergeCells.Remove();

        foreach (var cell in newMergeCells.Elements())
        {
            var mergeCell = new XMergeCell(cell);
            _xMergeCellInfos[mergeCell.XY1] = mergeCell;
        }
    }

    // A merge is carried through the fill by the <c> of its top-left cell, but a blank cell with the default
    // style may be left out of sheetData, and so may a row with no cells. Add an empty <c> (and <row>) for
    // such a merge, otherwise it is not written back.
    private void AddMissingMergeAnchorCells(XElement sheetData)
    {
        if (_xMergeCellInfos.Count == 0)
            return;

        var rowsByIndex = new Dictionary<int, XElement>();
        var groups = new List<(int Start, int End)>();
        var groupStart = 0;
        foreach (var row in sheetData.Elements(SpreadsheetNs + "row"))
        {
            if (!int.TryParse(row.Attribute("r")?.Value, out var rowIndex))
                continue;

            rowsByIndex[rowIndex] = row;
            var values = row.Elements(SpreadsheetNs + "c").Select(TemplateCell.SingleText).ToList();
            if (values.Contains("@group"))
                groupStart = rowIndex;
            else if (values.Contains("@endgroup") && groupStart > 0)
            {
                groups.Add((groupStart, rowIndex));
                groupStart = 0;
            }
        }

        foreach (var mergeCell in _xMergeCellInfos.Values)
        {
            if (!rowsByIndex.TryGetValue(mergeCell.Y1, out var row))
            {
                // A group repeats its body by the number of rows it has, so a row added inside it
                // would change where each pass is written. Leave such merges as they are.
                if (groups.Any(g => mergeCell.Y1 > g.Start && mergeCell.Y1 < g.End))
                    continue;

                row = new XElement(SpreadsheetNs + "row", new XAttribute("r", mergeCell.Y1));
                var nextRow = sheetData.Elements(SpreadsheetNs + "row")
                    .FirstOrDefault(r => int.TryParse(r.Attribute("r")?.Value, out var index) && index > mergeCell.Y1);

                if (nextRow is null)
                    sheetData.Add(row);
                else
                    nextRow.AddBeforeSelf(row);

                rowsByIndex[mergeCell.Y1] = row;
            }

            var cells = row.Elements(SpreadsheetNs + "c").ToList();
            if (cells.Any(c => c.Attribute("r")?.Value == mergeCell.XY1))
                continue;

            var anchor = new XElement(SpreadsheetNs + "c", new XAttribute("r", mergeCell.XY1));
            var nextCell = cells.FirstOrDefault(c =>
                c.Attribute("r")?.Value is { } r &&
                CellReferenceConverter.GetNumericalIndex(StringHelper.GetLetters(r)) > mergeCell.X1);

            if (nextCell is null)
                row.Add(anchor);
            else
                nextCell.AddBeforeSelf(anchor);
        }
    }

    private static IEnumerable<ConditionalFormatRange> ParseConditionalFormatRanges(XElement worksheet)
    {
        // sqref is on each <conditionalFormatting>, the <cfRule> elements inside it only hold the rules
        foreach (var format in worksheet.Elements(SpreadsheetNs + "conditionalFormatting"))
        {
            var ranges = format.Attribute("sqref")?.Value.Split(' ');
            if (ranges is null)
                continue;

            List<Range> rangeList = [];
            foreach (var range in ranges)
            {
                var rangeValue = range.Split(':');
                if (rangeValue.Length == 0)
                    continue;

                if (rangeValue.Length == 1)
                {
                    if (CellRegex.Match(rangeValue[0]) is not { Success: true } match)
                        continue;

                    var row = int.Parse(match.Groups[2].Value);
                    var column = CellReferenceConverter.GetNumericalIndex(match.Groups[1].Value);

                    rangeList.Add(new Range
                    {
                        StartColumn = column,
                        StartRow = row,
                        EndColumn = column,
                        EndRow = row
                    });
                }
                else if (CellRegex.Match(rangeValue[0]) is { Success: true } match1 &&
                         CellRegex.Match(rangeValue[1]) is { Success: true } match2)
                {
                    rangeList.Add(new Range
                    {
                        StartColumn = CellReferenceConverter.GetNumericalIndex(match1.Groups[1].Value),
                        StartRow = int.Parse(match1.Groups[2].Value),
                        EndColumn = CellReferenceConverter.GetNumericalIndex(match2.Groups[1].Value),
                        EndRow = int.Parse(match2.Groups[2].Value)
                    });
                }
            }

            yield return new ConditionalFormatRange
            {
                Node = format,
                Ranges = rangeList
            };
        }
    }

    [CreateSyncVersion]
    private async Task WriteSheetXmlAsync(SheetWriter output, XElement worksheet, XElement sheetData, bool mergeCells = false, CancellationToken cancellationToken = default)
    {
        var conditionalFormatRanges = ParseConditionalFormatRanges(worksheet).ToList();
        var conditionalFormatReplacements = new Dictionary<(int FormatIndex, int RangeIndex), List<Range>>();
        // A normal row maps to a single output interval. Group rows may repeat in
        // disjoint intervals and still use the per-range replacements below.
        var formatRows = conditionalFormatRanges.Count != 0 && !_xRowInfos.Any(r => r.SpecialCellType == SpecialCellType.Group)
            ? new Dictionary<int, (int First, int Last)>() : null;

        var prefix = worksheet.GetPrefixOfNamespace(SpreadsheetNs);
        var fullPrefix = !string.IsNullOrEmpty(prefix) ? $"{prefix}:" : "";

        // Keep the original parents so LINQ to XML can resolve prefixes that are shadowed locally.
        // Filters, phonetic settings and conditional formats are written separately in schema order.
        var phoneticPr = worksheet.Element(SpreadsheetNs + "phoneticPr");
        var autoFilter = worksheet.Element(SpreadsheetNs + "autoFilter");
        bool WriteInPlace(XElement element) =>
            element != phoneticPr && element != autoFilter && element.Name != SpreadsheetNs + "conditionalFormatting";

        var beforeSheetData = sheetData.ElementsBeforeSelf().Where(WriteInPlace);
        var afterSheetData = sheetData.ElementsAfterSelf().Where(WriteInPlace).ToList();

        // Extract all elements that come after sheetData but before autoFilter to insert them back after the data has been handled
        var betweenSheetDataAndAutoFilter = afterSheetData.FindAll(e =>
            e.Name.LocalName is "sheetCalcPr" or "sheetProtection" or "protectedRanges" or "scenarios");
        afterSheetData.RemoveAll(e =>
            e.Name.LocalName is "sheetCalcPr" or "sheetProtection" or "protectedRanges" or "scenarios");
        
        // Extract all elements that come after autoFilter but before mergeCells to add them back at the correct place after autoFilter has been handled
        var betweenAutoFilterAndMergeCells = afterSheetData.FindAll(e =>
            e.Name.LocalName is "sortState" or "dataConsolidate" or "customSheetViews");
        afterSheetData.RemoveAll(e =>
            e.Name.LocalName is "sortState" or "dataConsolidate" or "customSheetViews");

        // Shadowing the remaining elements in afterSheetData to mark that they are to be inserted after mergeCells has been handled
        var afterMergeCells = afterSheetData;

        output.StartWorksheet(worksheet);
        foreach (var beforeElement in beforeSheetData)
        {
            await output.WriteElementAsync(beforeElement, cancellationToken).ConfigureAwait(false);
        }

        output.StartSheetData(sheetData);

        if (mergeCells)
        {
            MergeCells(_xRowInfos);
        }

        #region Generate rows and cells

        int rowIndexDiff = 0;

        // for formula cells
        int enumrowstart = -1;
        int enumrowend = -1;

        // for grouped cells
        bool groupingStarted = false;
        int groupStartCount = 0; // the @group rows left out so far
        int groupStartRowIndex = 0;
        int groupSize = 0;
        int groupIndex = 0;
        int groupRowCount = 0;
        int headerDiff = 0;
        bool isFirstRound = true;
        string prevHeader = "";
        int mergeRowCount = 0;

        for (int rowNo = 0; rowNo < _xRowInfos.Count; rowNo++)
        {
            var isHeaderRow = false;
            var currentHeader = "";

            var rowInfo = _xRowInfos[rowNo];

            var specialCellType = rowInfo.SpecialCellType;
            if (specialCellType == SpecialCellType.Group)
            {
                groupingStarted = true;
                groupStartCount++;
                groupStartRowIndex = rowNo;
                groupSize = rowInfo.GroupSize;
                isFirstRound = true;
                prevHeader = "";
                continue;
            }
            else if (specialCellType == SpecialCellType.Endgroup)
            {
                // Without an open group there is nothing to repeat or to close: the marker row is only left out
                if (!groupingStarted)
                    continue;

                // The rows are only repeated while the group has an item left. A group without rows has no items at all.
                if (groupIndex >= groupSize - 1)
                {
                    // Carry the completed group's expansion forward, not its item index.
                    rowIndexDiff += groupIndex * groupRowCount;
                    groupIndex = 0;
                    groupRowCount = 0;
                    groupingStarted = false;
                    groupStartRowIndex = 0;
                    headerDiff++;
                    continue;
                }

                rowNo = groupStartRowIndex;
                groupIndex++;
                isFirstRound = false;
                continue;
            }
            else if (specialCellType == SpecialCellType.Header)
            {
                isHeaderRow = true;
            }
            else if (mergeCells && specialCellType == SpecialCellType.Merge)
            {
                mergeRowCount++;
                continue;
            }

            // headerDiff counts the @endgroup rows and the headers left out, so the @group rows are subtracted on their own
            var groupingRowDiff = groupStartCount > 0
                ? groupIndex * groupRowCount - headerDiff - groupStartCount : 0;

            if (groupingStarted)
            {
                if (isFirstRound)
                {
                    groupRowCount++;
                }

                if (groupSize == 0)
                {
                    headerDiff++;
                    continue;
                }
            }

            var originRowIndex = rowInfo.OriginalRowIndex;
            var newRowIndex = originRowIndex + rowIndexDiff + groupingRowDiff - mergeRowCount;
            if (rowInfo.Collections.Count != 0)
            {
                enumrowstart = newRowIndex;
                var generateCellValuesContext = new GenerateCellValuesContext
                {
                    CurrentHeader = currentHeader,
                    HeaderDiff = headerDiff,
                    IsFirst = true,
                    NewRowIndex = newRowIndex,
                    PrevHeader = prevHeader,
                    RowIndexDiff = rowIndexDiff,
                };

                generateCellValuesContext = await GenerateCellValuesAsync(generateCellValuesContext, output,
                    mergeRowCount, isHeaderRow, rowInfo, groupingRowDiff, groupingStarted ? groupIndex : null, cancellationToken).ConfigureAwait(false);

                rowIndexDiff = generateCellValuesContext.RowIndexDiff;
                // Only active groups need skipped-item counts. Outside a group,
                // RowIndexDiff already accounts for emitted rows; a fully skipped header removes one template row.
                if (!groupingStarted)
                {
                    if (generateCellValuesContext.IsFirst && generateCellValuesContext.HeaderDiff > headerDiff)
                        rowIndexDiff--;
                }
                else
                    headerDiff = generateCellValuesContext.HeaderDiff;

                prevHeader = generateCellValuesContext.PrevHeader;
                newRowIndex = generateCellValuesContext.NewRowIndex;

                enumrowend = newRowIndex - 1;
                if (formatRows is not null)
                {
                    formatRows[originRowIndex] = (enumrowstart, enumrowend);
                    continue;
                }

                for (var formatIndex = 0; formatIndex < conditionalFormatRanges.Count; formatIndex++)
                {
                    var ranges = conditionalFormatRanges[formatIndex].Ranges;
                    for (var rangeIndex = 0; rangeIndex < ranges.Count; rangeIndex++)
                    {
                        var range = ranges[rangeIndex];
                        if (!range.ContainsRow(originRowIndex))
                            continue;

                        var key = (formatIndex, rangeIndex);
                        if (!conditionalFormatReplacements.TryGetValue(key, out var replacements))
                            conditionalFormatReplacements[key] = replacements = [];

                        // A fully skipped header emits no rows, so its range must be removed rather than
                        // rewritten to an invalid range such as A1:A0. Ranges that it does not cover remain.
                        if (enumrowend >= enumrowstart)
                            replacements.Add(range with { StartRow = enumrowstart, EndRow = enumrowend });
                    }
                }
            }
            else
            {
                if (formatRows is not null && newRowIndex != originRowIndex)
                    formatRows[originRowIndex] = (newRowIndex, newRowIndex);
                var rendered = RenderRow(rowInfo, newRowIndex, true, enumrowstart, enumrowend);
                await output.WriteElementAsync(rendered, cancellationToken).ConfigureAwait(false);

                //mergecells
                if (rowInfo.RowMercells is null)
                    continue;

                foreach (var mergeCell in rowInfo.RowMercells)
                {
                    var newMergeCell = new XMergeCell(mergeCell);
                    newMergeCell.Y1 = newMergeCell.Y1 + rowIndexDiff + groupingRowDiff - mergeRowCount;
                    newMergeCell.Y2 = newMergeCell.Y2 + rowIndexDiff + groupingRowDiff - mergeRowCount;
                    _newXMergeCellInfos.Add(newMergeCell);
                }
            }
            // get the row's all mergecells then update the rowindex
        }

        #endregion

        var newConditionalFormatRanges = new List<ConditionalFormatRange>();
        for (var formatIndex = 0; formatIndex < conditionalFormatRanges.Count; formatIndex++)
        {
            var conditionalFormat = conditionalFormatRanges[formatIndex];
            var ranges = new List<Range>();
            var wasUpdated = false;
            for (var rangeIndex = 0; rangeIndex < conditionalFormat.Ranges.Count; rangeIndex++)
            {
                if (formatRows is not null)
                {
                    // Follow actual template rows, including a footer. A reference to
                    // an unrelated empty area (such as C5 in #1082) stays in place.
                    var range = conditionalFormat.Ranges[rangeIndex];
                    var mapped = range;
                    if (formatRows.TryGetValue(range.StartRow, out var start))
                        mapped.StartRow = start.First;
                    if (formatRows.TryGetValue(range.EndRow, out var end))
                        mapped.EndRow = end.Last;
                    wasUpdated |= mapped.StartRow != range.StartRow || mapped.EndRow != range.EndRow;
                    if (mapped.StartRow <= mapped.EndRow)
                        ranges.Add(mapped);
                }
                else if (conditionalFormatReplacements.TryGetValue((formatIndex, rangeIndex), out var replacements))
                {
                    wasUpdated = true;
                    ranges.AddRange(replacements);
                }
                else
                {
                    ranges.Add(conditionalFormat.Ranges[rangeIndex]);
                }
            }

            if (!wasUpdated)
            {
                newConditionalFormatRanges.Add(conditionalFormat);
                continue;
            }

            if (ranges.Count == 0 || conditionalFormat.Node is null)
                continue;

            conditionalFormat.Node.SetAttributeValue("sqref",
                string.Join(" ", ranges.Select(r => $"{CellReferenceConverter.GetAlphabeticalIndex(r.StartColumn)}{r.StartRow}:{CellReferenceConverter.GetAlphabeticalIndex(r.EndColumn)}{r.EndRow}")));
            newConditionalFormatRanges.Add(new ConditionalFormatRange
            {
                Node = conditionalFormat.Node,
                Ranges = ranges
            });
        }

        output.EndElement();

        // ECMA-376 element order: sheetData → sheetCalcPr → sheetProtection → protectedRanges → scenarios →
        // autoFilter → sortState → dataConsolidate → customSheetViews → mergeCells → phoneticPr → conditionalFormatting
        // 0. elements of the original sheet that must come before autoFilter and mergeCells (#1077)
        foreach (var element in betweenSheetDataAndAutoFilter)
        {
            await output.WriteElementAsync(element, cancellationToken).ConfigureAwait(false);
        }

        // 1. autoFilter (must come before mergeCells)
        if (autoFilter is not null)
        {
            await output.WriteElementAsync(autoFilter, cancellationToken).ConfigureAwait(false);
        }

        // 1b. elements of the original sheet that sit between autoFilter and mergeCells
        foreach (var element in betweenAutoFilterAndMergeCells)
        {
            await output.WriteElementAsync(element, cancellationToken).ConfigureAwait(false);
        }

        // 2. mergeCells
        if (_newXMergeCellInfos.Count != 0)
        {
            await output.WriteRawAsync($"<{fullPrefix}mergeCells count=\"{_newXMergeCellInfos.Count}\">", cancellationToken).ConfigureAwait(false);
            foreach (var cell in _newXMergeCellInfos)
            {
                await output.WriteRawAsync(cell.ToXmlString(prefix), cancellationToken).ConfigureAwait(false);
            }
            await output.WriteRawAsync($"</{fullPrefix}mergeCells>\r\n", cancellationToken).ConfigureAwait(false);
        }

        // 3. phoneticPr
        if (phoneticPr is not null)
        {
            await output.WriteElementAsync(phoneticPr, cancellationToken).ConfigureAwait(false);
        }

        // 4. conditionalFormatting
        foreach (var conditionalFormat in newConditionalFormatRanges)
        {
            if (conditionalFormat.Node is not { } conditionalFormatNode)
                continue;

            await output.WriteElementAsync(conditionalFormatNode, cancellationToken).ConfigureAwait(false);
        }

        var hasImagesForSheet = _files.Exists(file => file.SheetIndex == _currentSheetIndex && file.IsImage);
        var shouldWriteDrawing = hasImagesForSheet && !worksheet.Elements(SpreadsheetNs + "drawing").Any();
        var drawingWritten = false;

        foreach (var afterElement in afterMergeCells)
        {
            if (shouldWriteDrawing && !drawingWritten)
            {
                var isDrawingPrecedingElement = afterElement.Name.LocalName is "legacyDrawing" or "legacyDrawingHF"
                    or "drawingHF" or "picture" or "oleObjects" or "controls" or "webPublishItems" or "tableParts" or "extLst";

                if (isDrawingPrecedingElement)
                {
                    output.WriteDrawingReference(prefix, _currentSheetIndex);
                    drawingWritten = true;
                }
            }

            await output.WriteElementAsync(afterElement, cancellationToken).ConfigureAwait(false);
        }

        if (shouldWriteDrawing && !drawingWritten)
        {
            output.WriteDrawingReference(prefix, _currentSheetIndex);
        }

        output.EndElement();
    }

    [CreateSyncVersion]
    private async Task<GenerateCellValuesContext> GenerateCellValuesAsync(
        GenerateCellValuesContext generateCellValuesContext,
        SheetWriter output,
        int mergeRowCount,
        bool isHeaderRow,
        XRowInfo rowInfo,
        int groupingRowDiff,
        int? groupIndex,
        CancellationToken cancellationToken = default)
    {
        var rowIndexDiff = generateCellValuesContext.RowIndexDiff;
        var headerDiff = generateCellValuesContext.HeaderDiff;
        var prevHeader = generateCellValuesContext.PrevHeader;
        var newRowIndex = generateCellValuesContext.NewRowIndex;
        var isFirst = generateCellValuesContext.IsFirst;
        var currentHeader = generateCellValuesContext.CurrentHeader;
        var enumStart = newRowIndex;
        var count = groupIndex.HasValue ? 1 : rowInfo.ItemCount;
        var enumEnd = enumStart + count * rowInfo.RowHeight - 1;
        foreach (var index in rowInfo.SelectItems(groupIndex))
        {
            cancellationToken.ThrowIfCancellationRequested();
            rowInfo.Values.Clear();
            foreach (var source in rowInfo.Collections)
                if (source.Item is not null)
                    FillItemValues(rowInfo, source, isHeaderRow, ref currentHeader);

            // Skip duplicate headers before evaluating markup, which may be invalid on a skipped row.
            if (isHeaderRow)
            {
                if (currentHeader == prevHeader)
                {
                    headerDiff++;
                    continue;
                }

                prevHeader = currentHeader;
            }

            var rendered = RenderRow(rowInfo, newRowIndex, isFirst, enumStart, enumEnd);
            await output.WriteElementAsync(rendered, cancellationToken).ConfigureAwait(false);

            // note: only first time need add diff https://user-images.githubusercontent.com/12729184/114494728-6bceda80-9c4f-11eb-9685-8b5ed054eabe.png
            if (!isFirst)
            {
                rowIndexDiff += rowInfo.RowHeight;
            }
            else
            {
                isFirst = false;
            }

            var mergeBaseRowIndex = newRowIndex;
            newRowIndex += rowInfo.RowHeight;

            //mergecells
            if (rowInfo.RowMercells is null)
                continue;

            foreach (var mergeCell in rowInfo.RowMercells)
            {
                var newMergeCell = new XMergeCell(mergeCell);
                newMergeCell.Y1 = newMergeCell.Y1 + rowIndexDiff + groupingRowDiff - mergeRowCount;
                newMergeCell.Y2 = newMergeCell.Y2 + rowIndexDiff + groupingRowDiff - mergeRowCount;
                _newXMergeCellInfos.Add(newMergeCell);
            }

            // Last merge one don't add new row, or it'll get duplicate result like : https://github.com/mini-software/MiniExcel/issues/207#issuecomment-824550950
            if (index + 1 == count)
                continue;

            // https://github.com/mini-software/MiniExcel/assets/12729184/1a699497-57e8-4602-b01e-9ffcfef1478d
            // https://github.com/mini-software/MiniExcel/issues/207#issuecomment-824518897
            for (int i = 1; i < rowInfo.RowHeight; i++)
            {
                mergeBaseRowIndex++;

                var newRow = new XElement(rowInfo.Row);
                newRow.SetAttributeValue("r", mergeBaseRowIndex);
                foreach (var newCell in newRow.Elements(SpreadsheetNs + "c"))
                {
                    newCell.SetAttributeValue("r", StringHelper.GetLetters(newCell.Attribute("r")!.Value) + mergeBaseRowIndex);
                    newCell.Attribute("t")?.Remove();
                    newCell.RemoveNodes();
                }

                await output.WriteElementAsync(newRow, cancellationToken).ConfigureAwait(false);
            }
        }

        return new GenerateCellValuesContext
        {
            CurrentHeader = currentHeader,
            HeaderDiff = headerDiff,
            IsFirst = isFirst,
            NewRowIndex = newRowIndex,
            PrevHeader = prevHeader,
            RowIndexDiff = rowIndexDiff,
        };
    }

    /// <summary>
    /// Formats the given cell value into a string representation suitable for OpenXml injection.
    /// Handles specific types like booleans, dates, enums, and numeric values.
    /// </summary>
    private string GetFormattedValue(PropertyInfo? property, object? cellValue, Type? type)
    {
        if (cellValue is null or DBNull)
            return "";
        if (type == typeof(bool))
            return cellValue is true ? "1" : "0";

        string? text;
        if (cellValue is DateTime date)
        {
            text = date.ToString(GetDateFormat(property), _configuration.Culture);
        }
        else if (type?.IsEnum is true)
        {
            var name = Enum.GetName(type, cellValue) ?? "";
            text = type.GetField(name)?.GetCustomAttribute<DescriptionAttribute>()?.Description ?? name;
        }
        else if (TypeHelper.IsNumericType(type) && cellValue is IFormattable number)
        {
            // Integers and decimals can be written directly. Keep the previous conversion for
            // floating-point values, including its fallback for exponent notation.
            if (cellValue is not (float or double))
                return number.ToString(null, CultureInfo.InvariantCulture);

            text = cellValue.ToString();
            if (decimal.TryParse(text, out var decimalValue))
                return decimalValue.ToString(CultureInfo.InvariantCulture);
        }
        else
        {
            text = cellValue.ToString();
        }

        var encoded = XmlHelper.EncodeString(text) ?? "";
        return encoded.StartsWith("$=") || encoded.StartsWith("=") ? $"'{encoded}" : encoded;
    }

    private string GetDateFormat(PropertyInfo? property)
    {
        const string defaultFormat = "yyyy-MM-dd HH:mm:ss";
        if (property is null)
            return defaultFormat;

        if (!_dateFormats.TryGetValue(property, out var format))
        {
            format = property.GetAttributeValue((MiniExcelFormatAttribute x) => x.Format)
                     ?? property.GetAttributeValue((MiniExcelColumnAttribute x) => x.Format)
                     ?? defaultFormat;
            _dateFormats.Add(property, format);
        }

        return format;
    }

    private static void MergeCells(List<XRowInfo> xRowInfos)
    {
        var mergeTaggedColumns = new Dictionary<XChildNode, XChildNode>();
        var columns = xRowInfos
            .SelectMany(s => s.Row.Elements(SpreadsheetNs + "c"))
            .Where(s => !string.IsNullOrEmpty(s.Value))
            .Select(s =>
            {
                var att = s.Attribute("r");
                return new XChildNode
                {
                    // Only a single text node can be a marker. Compare the full cell value
                    // as before, including rich-text runs and formula text with its cache.
                    ControlText = TemplateCell.SingleText(s),
                    InnerText = s.Value,
                    ColIndex = StringHelper.GetLetters(att!.Value),
                    RowIndex = StringHelper.GetNumber(att.Value)
                };
            })
            .OrderBy(x => x.RowIndex)
            .ToList();

        var mergeColumns = columns.Where(s => s.ControlText?.Contains("@merge") is true).ToList();
        var endMergeColumns = columns.Where(s => s.ControlText?.Contains("@endmerge") is true).ToList();
        var mergeLimitColumn = mergeColumns.FirstOrDefault(x => x.ControlText?.Contains("@mergelimit") is true);

        foreach (var mergeColumn in mergeColumns)
        {
            var endMergeColumn = endMergeColumns.FirstOrDefault(s =>
                s.ColIndex == mergeColumn.ColIndex && s.RowIndex > mergeColumn.RowIndex);

            if (endMergeColumn is not null)
            {
                mergeTaggedColumns[mergeColumn] = endMergeColumn;
            }
        }

        if (mergeTaggedColumns.Count <= 0)
            return;

        var calculatedColumns = new List<XChildNode>();
        foreach (var taggedColumn in mergeTaggedColumns)
        {
            calculatedColumns.AddRange(columns.Where(x =>
                x.ColIndex == taggedColumn.Key.ColIndex && 
                x.RowIndex > taggedColumn.Key.RowIndex &&
                x.RowIndex < taggedColumn.Value.RowIndex));
        }

        var lastMergeCellIndexes = new Dictionary<int, MergeCellIndex>();
        foreach (var rowInfo in xRowInfos)
        {
            var row = rowInfo.Row;
            var childNodes = row.Elements(SpreadsheetNs + "c");

            foreach (var node in childNodes)
            {
                var att = node.Attribute("r")!;
                var nodeLetter = StringHelper.GetLetters(att.Value);
                var nodeNumber = StringHelper.GetNumber(att.Value);

                var value = node.Value;
                if (!string.IsNullOrEmpty(value))
                {
                    var xmlNodes = calculatedColumns
                        .Where(j =>
                            j.InnerText == value &&
                            j.ColIndex == nodeLetter)
                        .OrderBy(s => s.RowIndex)
                        .ToList();

                    if (xmlNodes.Count > 1)
                    {
                        if (mergeLimitColumn is not null)
                        {
                            var limitedNode = calculatedColumns.First(j =>
                                j.ColIndex == mergeLimitColumn.ColIndex && j.RowIndex == nodeNumber);

                            var limitedMaxNode = calculatedColumns.Last(j =>
                                j.ColIndex == mergeLimitColumn.ColIndex && j.InnerText == limitedNode.InnerText);

                            xmlNodes = xmlNodes
                                .Where(j =>
                                    j.RowIndex >= limitedNode.RowIndex &&
                                    j.RowIndex <= limitedMaxNode.RowIndex)
                                .ToList();
                        }

                        var firstRow = xmlNodes.FirstOrDefault();
                        var lastRow = xmlNodes.LastOrDefault(s =>
                            s.RowIndex <= firstRow?.RowIndex + xmlNodes.Count &&
                            s.RowIndex != firstRow?.RowIndex);

                        if (firstRow is not null && lastRow is not null)
                        {
                            var mergeCell = new XMergeCell(firstRow.ColIndex, firstRow.RowIndex, lastRow.ColIndex, lastRow.RowIndex);
                            var mergeIndexResult = lastMergeCellIndexes.TryGetValue(mergeCell.X1, out var mergeIndex);

                            if (!mergeIndexResult ||
                                mergeCell.Y1 < mergeIndex?.RowStart ||
                                mergeCell.Y2 > mergeIndex?.RowEnd)
                            {
                                lastMergeCellIndexes[mergeCell.X1] = new MergeCellIndex(mergeCell.Y1, mergeCell.Y2);

                                rowInfo.RowMercells ??= [];
                                rowInfo.RowMercells.Add(mergeCell);
                            }
                        }
                    }
                }
            }
        }
    }

    private XElement RenderRow(XRowInfo row, int rowIndex,
        bool first, int enumStart = -1, int enumEnd = -1)
    {
        row.Render(rowIndex, first, enumStart, enumEnd, _calcChainCellRefs);

        // Image capture removes markers from the text. Leave the original runs intact for later items.
        var hasImages = _pendingImages.Count != 0 || _capturedImages.Count != 0;
        if (!hasImages || !row.Cells.Any(cell => cell.HasImage))
            return row.Row;

        var rendered = new XElement(row.Row);
        CaptureAndClearImageMarkers(rendered, _currentSheetIndex);
        return rendered;
    }

    // A normal import concatenates rich-text runs. Templates need their original boundaries and
    // formatting, including when several cells refer to the same shared string.
    private sealed class TemplateSharedStrings : IDisposable
    {
        private readonly IDictionary<int, string> _plain;
        private readonly Dictionary<int, XElement> _rich = [];

        public TemplateSharedStrings(ZipArchiveEntry? entry, OpenXmlConfiguration configuration)
        {
            _plain = configuration.EnableSharedStringCache && entry?.Length >= configuration.SharedStringCacheSize
                ? new SharedStringsDiskCache(configuration.SharedStringCachePath)
                : new Dictionary<int, string>();
        }

        public void Add(int index, XElement item, XElement context)
        {
            var hasMetadata = TemplateCell.HasMetadata(item);
            if (hasMetadata || item.Element(SpreadsheetNs + "r") is not null || item.Element(SpreadsheetNs + "rPh") is not null ||
                item.Element(SpreadsheetNs + "t")?.FirstNode?.NextNode is not null)
            {
                if (hasMetadata)
                    CopyCompatibility(context, item);
                item.Name = SpreadsheetNs + "is";
                _rich[index] = item;
                _plain[index] = ""; // disk cache indexes must be contiguous
            }
            else
            {
                _plain[index] = item.Element(SpreadsheetNs + "t")?.Value ?? "";
            }
        }

        public XElement? GetInlineString(int index)
        {
            if (_rich.TryGetValue(index, out var item))
                return new XElement(item);
            return index >= 0 && _plain.ContainsKey(index)
                ? new XElement(SpreadsheetNs + "is", new XElement(SpreadsheetNs + "t", _plain[index]))
                : null;
        }

        public void Dispose() => (_plain as IDisposable)?.Dispose();
    }

    [CreateSyncVersion]
    private static async Task ReadTemplateSharedStringsAsync(ZipArchiveEntry? entry, TemplateSharedStrings shared, CancellationToken cancellationToken)
    {
        if (entry is null)
            return;

        var stream = await entry.OpenAsync(cancellationToken).ConfigureAwait(false);
        await using var disposableStream = stream.ConfigureAwait(false);
        var settings = XmlReaderHelper.GetXmlReaderSettings();
        settings.IgnoreComments = false;
        using var reader = XmlReader.Create(stream, settings);
        if (!reader.IsStartElement("sst", Schemas.SpreadsheetmlXmlMain))
            return;
        var context = ReadSharedStringContext(reader);
        if (!await reader.ReadFirstContentAsync(cancellationToken).ConfigureAwait(false))
            return;

        var index = 0;
        while (!reader.EOF)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (reader.IsStartElement("si", Schemas.SpreadsheetmlXmlMain))
            {
#if NET
                var item = (XElement)await XNode.ReadFromAsync(reader, cancellationToken).ConfigureAwait(false);
#else
                var item = (XElement)XNode.ReadFrom(reader);
#endif
                shared.Add(index++, item, context);
            }
            else if (!await reader.SkipContentAsync(cancellationToken).ConfigureAwait(false))
            {
                break;
            }
        }
    }

    private static void InjectSharedStrings(TemplateSharedStrings sharedStrings, IEnumerable<XElement> rows)
    {
        foreach (var cell in rows.Elements(SpreadsheetNs + "c"))
        {
            if ((string?)cell.Attribute("t") != ExcelDataTypes.SharedString ||
                cell.Element(SpreadsheetNs + "v") is not { } value ||
                sharedStrings.GetInlineString((int)value) is not { } inline)
                continue;

            value.ReplaceWith(inline);
            cell.SetAttributeValue("t", ExcelDataTypes.InlineString);
        }
    }

    private static void CollectDictionaryKeys(IDictionary<string, MemberInfo> propsMap, IDictionary<string, object?> dictionary)
    {
        foreach (var kv in dictionary)
        {
            if (!propsMap.TryGetValue(kv.Key, out var member))
            {
                member = new MemberInfo();
                propsMap.Add(kv.Key, member);
            }

            // Text fits every value, so the other values of the key do not have to be checked.
            if (member.UnderlyingMemberType == typeof(object))
                continue;

            // Empty values do not tell the type of the key: it stays null until the first value that is not empty.
            if (kv.Value is not (null or DBNull))
                member.UnderlyingMemberType = GetCommonType(member.UnderlyingMemberType, kv.Value.GetType());
        }
    }

    /// <summary>
    /// Returns a type that fits the values of both types: a numeric type if both are numeric, otherwise the closest common
    /// base class, which is neither numeric nor boolean if the types differ, so that the cells are written as text.
    /// Strings return <see cref="object"/>, because no other type can change the result.
    /// </summary>
    private static Type GetCommonType(Type? current, Type next)
    {
        if (next == typeof(string))
            return typeof(object);

        if (current is null || current == next)
            return next;

        if (IsNumber(current) && IsNumber(next))
            return TypeHelper.IsNumericType(current) ? current : next; // `byte` and `sbyte` are not written as numbers

        while (!current.IsAssignableFrom(next))
            current = current.BaseType!;

        return current;

        static bool IsNumber(Type type) => !type.IsEnum && Type.GetTypeCode(type) is >= TypeCode.SByte and <= TypeCode.Decimal;
    }

    private void UpdateDimensionAndGetRowsInfo(IDictionary<string, object?> inputMaps, XElement worksheet,
        IEnumerable<XElement> rows, CancellationToken cancellationToken = default)
    {
        string[] refs;
        if (worksheet.Element(SpreadsheetNs + "dimension") is { } dimension && 
            dimension.Attribute("ref") is { Value: var @ref })
        {
            refs = @ref.Split(':');
        }
        else
        {
            // ==== add dimension element if not found ====

            var firstCell = rows.FirstOrDefault()?.Elements(SpreadsheetNs + "c").FirstOrDefault();
            var lastCell = rows.LastOrDefault()?.Elements(SpreadsheetNs + "c").LastOrDefault();

            var dimStart = firstCell?.Attribute("r")?.Value ?? "";
            var dimEnd = lastCell?.Attribute("r")?.Value ?? "";

            refs = [dimStart, dimEnd];

            dimension = new XElement(SpreadsheetNs + "dimension");
            worksheet.AddFirst(dimension);
        }

        var textCache = new Dictionary<string, TemplateText>();
        foreach (var row in rows)
        {
            cancellationToken.ThrowIfCancellationRequested();
            EnsureSpreadsheetPrefix(row);
            var rowInfo = new XRowInfo(row);
            _xRowInfos.Add(rowInfo);
            foreach (var cell in row.Elements(SpreadsheetNs + "c"))
            {
                EnsureSpreadsheetPrefix(cell);
                var reference = cell.Attribute("r")!.Value;
                if (_xMergeCellInfos.TryGetValue(reference, out var merge))
                {
                    rowInfo.RowMercells ??= [];
                    rowInfo.RowMercells.Add(merge);
                }

                var template = new TemplateCell(cell, textCache);
                rowInfo.Cells.Add(template);
                foreach (var key in template.Keys)
                {
                    if (key.StartsWith("$", StringComparison.Ordinal))
                        continue;

                    var path = key.Split('.');
                    if (!inputMaps.TryGetValue(path[0], out var root))
                    {
                        if (!_configuration.IgnoreTemplateParameterMissing)
                        {
                            // A conditional parameter is required only if its branch is selected.
                            if (!template.HasCondition)
                                throw new KeyNotFoundException($"The parameter '{path[0]}' was not found.");
                            (rowInfo.MissingParameters ??= []).Add(key);
                            continue;
                        }

                        if (path.Length == 1)
                            template.Scalars[key] = string.Empty;
                        continue;
                    }

                    if (root is DataTable or IEnumerable and not (string or byte[]))
                    {
                        template.Repeat = true;
                        var binding = rowInfo.BindCollection(path[0], root, cancellationToken);
                        // Later rows can replay a single-use source from the private sheet map.
                        if (root is IEnumerable && !ReferenceEquals(root, binding.Items))
                            inputMaps[path[0]] = binding.Items;
                        if (merge is not null)
                            rowInfo.RowHeight = Math.Max(rowInfo.RowHeight, merge.Height);

                        if (template.WholeKey == key)
                            template.SetType(binding.GetMemberType(path));
                    }
                    else
                    {
                        BindScalar(template, key, path, root);
                    }
                }
            }

            rowInfo.BindMarkup();
        }

        // Compute the group size before writing the dimension. Every row in a group
        // repeats together, even if the longest collection only appears on its last row.
        var maxRowIndexDiff = 0;
        var groupSize = 0;
        for (var i = 0; i < _xRowInfos.Count; i++)
        {
            var row = _xRowInfos[i];
            if (row.SpecialCellType == SpecialCellType.Group)
            {
                groupSize = 0;
                for (var j = i + 1; j < _xRowInfos.Count; j++)
                {
                    var member = _xRowInfos[j];
                    if (member.SpecialCellType is SpecialCellType.Endgroup or SpecialCellType.Group)
                        break;

                    // TODO: Consider removing this compatibility check. The group size already
                    // accounts for collections on later rows, so the first row could be static.
                    if (j == i + 1 && member.Collections.Count == 0)
                        throw new ArgumentOutOfRangeException(nameof(rows),
                            $"The first row after @group (row {member.OriginalRowIndex}) must reference a collection.");

                    groupSize = Math.Max(groupSize, member.ItemCount);
                }
                row.GroupSize = groupSize;
                continue;
            }
            if (row.SpecialCellType == SpecialCellType.Endgroup)
                groupSize = 0;

            var count = Math.Max(groupSize, row.ItemCount);
            maxRowIndexDiff += Math.Max(0, count - 1) * row.RowHeight;
        }

        // e.g <dimension ref=\"A1:B6\" /> we only need to update B6 to BMaxRowIndex
        if (refs.Length == 2)
        {
            var letter = StringHelper.GetLetters(refs[1]);
            var digit = StringHelper.GetNumber(refs[1]);
            dimension.SetAttributeValue("ref", $"{refs[0]}:{letter}{digit + maxRowIndexDiff}");
        }
        else
        {
            var letter = StringHelper.GetLetters(refs[0]);
            var digit = StringHelper.GetNumber(refs[0]);
            dimension.SetAttributeValue("ref", $"A1:{letter}{digit + maxRowIndexDiff}");
        }
    }

    /// <summary>
    /// Splits an @if ... @endif block taken from the cell XML into its lines.
    /// The XML writer writes the line breaks of the cell text as Environment.NewLine ("\r\n" on Windows), and a template
    /// can contain "\r\n" as well, so splitting at '\n' alone would leave a '\r' at the end of every line, and with it at the
    /// end of the last operand of a condition ("Jack\r" is not "Jack") and of the text that is written to the cell.
    /// </summary>
    internal static string[] SplitIfBlock(string block) => block.Replace("\r\n", "\n").Split('\n');

    private static bool EvaluateStatement(object? tagValue, string comparisonOperator, string value)
    {
        return tagValue switch
        {
            // Numbers in the template are read with the invariant culture: with the current culture "3.5" is 35 where "." is the group separator
            double dtg when double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var doubleNumber) => comparisonOperator switch
            {
                "==" => dtg.Equals(doubleNumber),
                "!=" => !dtg.Equals(doubleNumber),
                ">" => dtg > doubleNumber,
                "<" => dtg < doubleNumber,
                ">=" => dtg >= doubleNumber,
                "<=" => dtg <= doubleNumber,
                _ => throw new InvalidDataException($"Invalid comparison operator: {comparisonOperator}")
            },
            
            int itg when int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var intNumber) => comparisonOperator switch
            {
                "==" => itg.Equals(intNumber),
                "!=" => !itg.Equals(intNumber),
                ">" => itg > intNumber,
                "<" => itg < intNumber,
                ">=" => itg >= intNumber,
                "<=" => itg <= intNumber,
                _ => throw new InvalidDataException($"Invalid comparison operator: {comparisonOperator}")
            },
            
            DateTime dttg when DateTime.TryParse(value, out var date) => comparisonOperator switch
            {
                "==" => dttg.Equals(date),
                "!=" => !dttg.Equals(date),
                ">" => dttg > date,
                "<" => dttg < date,
                ">=" => dttg >= date,
                "<=" => dttg <= date,
                _ => throw new InvalidDataException($"Invalid comparison operator: {comparisonOperator}")
            },
            
            string stg => comparisonOperator switch
            {
                "==" => stg == value,
                "!=" => stg != value,
                _ => throw new InvalidDataException($"Invalid comparison operator: {comparisonOperator}")
            },
            
            _ => false
        };
    }
}
