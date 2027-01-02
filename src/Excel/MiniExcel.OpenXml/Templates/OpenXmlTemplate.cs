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

using CalcChainHelper = Apache.Luovell.OpenXml.Utils.CalcChainHelper;

namespace Apache.Luovell.OpenXml.Templates;

internal partial class OpenXmlTemplate : IMiniExcelTemplate
{
#if NET
    [GeneratedRegex(@"sheet\d+\.xml")] private static partial Regex WorksheetPathRegex();
    private static readonly Regex WorksheetPathRegexImpl = WorksheetPathRegex();
#else
    private static readonly Regex WorksheetPathRegexImpl = new(@"sheet\d+\.xml", RegexOptions.Compiled);
#endif

    private readonly Stream _outputFileStream;
    private readonly OpenXmlConfiguration _configuration;
    private readonly OpenXmlValueExtractor _inputValueExtractor;
    private readonly StringBuilder _calcChainContent = new();

    internal OpenXmlTemplate(Stream stream, IMiniExcelConfiguration? configuration, OpenXmlValueExtractor inputValueExtractor)
    {
        _outputFileStream = stream;
        _configuration = (OpenXmlConfiguration?)configuration ?? OpenXmlConfiguration.Default;
        _inputValueExtractor = inputValueExtractor;
    }

    [CreateSyncVersion]
    public async Task SaveAsByTemplateAsync(string templatePath, object value, CancellationToken cancellationToken = default)
    {
        var stream = File.Open(templatePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        await using var disposableStream = stream.ConfigureAwait(false); 

        await SaveAsByTemplateAsync(stream, value, cancellationToken).ConfigureAwait(false);
    }

    [CreateSyncVersion]
    public async Task SaveAsByTemplateAsync(byte[] templateBytes, object value, CancellationToken cancellationToken = default)
    {
        var stream = new MemoryStream(templateBytes);
        await using var disposableStream = stream.ConfigureAwait(false); 

        await SaveAsByTemplateAsync(stream, value, cancellationToken).ConfigureAwait(false);
    }

    [CreateSyncVersion]
    public async Task SaveAsByTemplateAsync(Stream templateStream, object value, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (!templateStream.CanSeek)
            throw new ArgumentException("The template stream must be seekable");

        ResetImageState();
        using var imageStateScope = new ImageStateScope(this);

        ThrowHelper.ThrowIfInvalidOpenXml(templateStream);
        var templateArchive = await OpenXmlZip.CreateAsync(templateStream, cancellationToken: cancellationToken).ConfigureAwait(false);
        await using var disposableTemplateArchive = templateArchive.ConfigureAwait(false);
        var originalArchive = templateArchive.ZipFile;

        var outputFileArchive = await OpenXmlZip.CreateAsync(_outputFileStream, mode: ZipArchiveMode.Create, true, Encoding.UTF8, isUpdateMode: false, cancellationToken: cancellationToken).ConfigureAwait(false);
        await using var disposableOutputFileArchive = outputFileArchive.ConfigureAwait(false);

        outputFileArchive.EntryCollection = originalArchive.Entries;
        foreach (var entry in templateArchive.Entries)
            outputFileArchive.Entries.Add(entry.Key, entry.Value);

        // sheet name map
        var sheetNamesMap = await GetSheetNameMapAsync(originalArchive, cancellationToken).ConfigureAwait(false);
        var templateDrawings = await GetTemplateDrawingPathsAsync(originalArchive, sheetNamesMap, cancellationToken).ConfigureAwait(false);
        var replacedPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var templateDrawing in templateDrawings.Values)
        {
            replacedPaths.Add(templateDrawing.DrawingPath);
            replacedPaths.Add(templateDrawing.DrawingRelsPath);
        }

        // Template worksheet rels are merged with our drawing relationship (or written back verbatim),
        // so they must not be copied as-is.
        var templateSheetRels = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (sheetPath, sheetName) in sheetNamesMap)
        {
            if (ParametrizedSheetRegexImpl.IsMatch(sheetName))
                continue;

            var relsPath = $"xl/worksheets/_rels/{Path.GetFileName(sheetPath)}.rels";
            if (originalArchive.GetEntry(relsPath) is not null)
            {
                templateSheetRels.Add(relsPath);
                replacedPaths.Add(relsPath);
            }
        }

        // Iterate through each entry in the original archive
        foreach (var entry in originalArchive.Entries)
        {
            var entryName = entry.FullName.TrimStart('/');
            if (entryName.StartsWith(ExcelFileNames.WorksheetBase, StringComparison.OrdinalIgnoreCase) || 
                entryName.Equals(ExcelFileNames.CalcChain, StringComparison.OrdinalIgnoreCase) ||
                entryName.Equals(ExcelFileNames.ContentTypes, StringComparison.OrdinalIgnoreCase) ||
                entryName.Equals(ExcelFileNames.Workbook, StringComparison.OrdinalIgnoreCase) ||
                entryName.Equals(ExcelFileNames.WorkbookRels, StringComparison.OrdinalIgnoreCase) ||
                replacedPaths.Contains(entryName))
            {
                continue;
            }

            // Create a new entry in the new archive with the same name
            var newEntry = outputFileArchive.ZipFile.CreateEntry(entry.FullName);

            // Copy the content of the original entry to the new entry
            var originalEntryStream = await entry.OpenAsync(cancellationToken).ConfigureAwait(false);
            await using var disposableEntryStream = originalEntryStream.ConfigureAwait(false);

            var newEntryStream = await newEntry.OpenAsync(cancellationToken).ConfigureAwait(false);
            await using var disposableNewEntryStream = newEntryStream.ConfigureAwait(false);

            await originalEntryStream.CopyToAsync(newEntryStream
#if NET
                , cancellationToken
#endif
            ).ConfigureAwait(false);
        }

        var sharedEntry = templateArchive.GetEntry(ExcelFileNames.SharedStrings);
        using var templateSharedStrings = new TemplateSharedStrings(sharedEntry, _configuration);
        await ReadTemplateSharedStringsAsync(sharedEntry, templateSharedStrings, cancellationToken).ConfigureAwait(false);

        var templateSheets = originalArchive.Entries
            .Where(entry => entry.FullName.TrimStart('/').StartsWith(ExcelFileNames.WorksheetBase, StringComparison.OrdinalIgnoreCase));

        int sheetIdx = 0;
        // collect all sheet info for batch add to config, avoid duplicated and missing sheet name when create mode
        List<(int Index, string Name)> allSheetInfos = [];

        foreach (var templateSheet in templateSheets)
        {
            // XRowInfos must be cleared for every sheet or it'll cause duplicates: https://user-images.githubusercontent.com/12729184/115003101-0fcab700-9ed8-11eb-9151-ca4d7b86d59e.png
            _xRowInfos.Clear();
            _xMergeCellInfos.Clear();
            _newXMergeCellInfos.Clear();
            _calcChainCellRefs.Clear();

            var templateSheetPath = templateSheet.FullName;
            var inputValues = _inputValueExtractor.ToValueDictionary(value);
            sheetNamesMap.TryGetValue(templateSheetPath, out var sheetName);

            if (await TryExpandParametrizedSheetAsync(outputFileArchive, sheetName, templateSharedStrings, sheetIdx, allSheetInfos, templateSheet, inputValues, cancellationToken).ConfigureAwait(false) is (true, var newIndex))
            {
                sheetIdx = newIndex;
            }
            else
            {
                sheetIdx++;
                var newSheetPath = WorksheetPathRegexImpl.Replace(templateSheetPath, $"sheet{sheetIdx}.xml");

                var outputZipEntry = outputFileArchive.ZipFile.CreateEntry(newSheetPath);
                var outputZipSheetEntryStream = await outputZipEntry.OpenAsync(cancellationToken).ConfigureAwait(false);
                await using var disposableSheetEntryStream = outputZipSheetEntryStream.ConfigureAwait(false);

                _currentSheetIndex = sheetIdx;
                if (templateDrawings.TryGetValue(templateSheetPath, out var templateDrawing))
                    _sheetTemplateDrawings[sheetIdx] = templateDrawing;

                var templateRelsPath = $"xl/worksheets/_rels/{Path.GetFileName(templateSheetPath)}.rels";
                if (templateSheetRels.Contains(templateRelsPath))
                    _sheetTemplateRels[sheetIdx] = templateRelsPath;

                await GenerateSheetByCreateModeAsync(templateSheet, outputZipSheetEntryStream, inputValues, templateSharedStrings, cancellationToken: cancellationToken).ConfigureAwait(false);
                // disposing writer disposes streams as well, read and parse calc functions before that

                allSheetInfos.Add((sheetIdx, sheetName));
                _calcChainContent.Append(CalcChainHelper.GetCalcChainContent(_calcChainCellRefs, sheetIdx));
            }
        }

        await EmitTemplateImagesAsync(originalArchive, outputFileArchive, templateDrawings, templateSheetRels, cancellationToken).ConfigureAwait(false);

        // The template's own calcChain cannot be reused: row insertion shifts formula cells and its
        // entries would point at the old addresses. It is regenerated from the rendered formulas —
        // and when none were rendered, dropped entirely, because a calcChain with no <c> entries is
        // schema-invalid and Excel rejects the whole package either way.
        // Excel rebuilds the chain on open, so dropping it is always safe.
        var calcChain = outputFileArchive.EntryCollection.FirstOrDefault(e
            => e.FullName.TrimStart('/').Equals(ExcelFileNames.CalcChain, StringComparison.OrdinalIgnoreCase));

        var contentTypesDoc = await LoadXmlAsync(originalArchive, ExcelFileNames.ContentTypes, cancellationToken).ConfigureAwait(false);
        var isValidCalcChain = calcChain is not null && _calcChainContent.Length > 0; 

        if (isValidCalcChain)
        {
            var calcChainEntry = outputFileArchive.ZipFile.CreateEntry(calcChain!.FullName);
            var calcChainStream = await calcChainEntry.OpenAsync(cancellationToken).ConfigureAwait(false);
            await using var disposableChainEntryStream = calcChainStream.ConfigureAwait(false);

            await CalcChainHelper.GenerateCalcChainSheetAsync(calcChainStream, _calcChainContent.ToString(), cancellationToken).ConfigureAwait(false);
        }
        else
        {
            var elements = contentTypesDoc.Root?.Elements();
            var calcChainRecord = elements?.FirstOrDefault(x => 
                x.Attribute("PartName")?.Value.TrimStart('/')
                    .Equals(ExcelFileNames.CalcChain, StringComparison.OrdinalIgnoreCase) is true
            );
            calcChainRecord?.Remove();
        }
        
        // saving the (possibly edited) [Content_Types].xml entry 
        EnsureImageContentTypes(contentTypesDoc);
        await SaveXmlToZipAsync(outputFileArchive.ZipFile, ExcelFileNames.ContentTypes, contentTypesDoc, cancellationToken).ConfigureAwait(false);

        // editing the workbook and its rels to reflect the new worksheets' metadata
        await BatchAddSheetsToWorkbookAsync(outputFileArchive.ZipFile, originalArchive, allSheetInfos, !isValidCalcChain, cancellationToken).ConfigureAwait(false);

#if NET10_0_OR_GREATER
        await outputFileArchive.ZipFile.DisposeAsync().ConfigureAwait(false);
#else
        outputFileArchive.ZipFile.Dispose();
#endif
    }
}
