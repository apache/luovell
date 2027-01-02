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
    private static readonly XNamespace PackageRelNs = Schemas.OpenXmlPackageRelationships;
    private static readonly XNamespace SpreadsheetRelNs = Schemas.SpreadsheetmlXmlRelationships;

#if NET
    [GeneratedRegex(@"\$([^$]+)\$")] private static partial Regex ParametrizedSheetRegex();
    private static readonly Regex ParametrizedSheetRegexImpl = ParametrizedSheetRegex();
#else
    private static readonly Regex ParametrizedSheetRegexImpl = new(@"\$([^$]+)\$", RegexOptions.Compiled);
#endif

    private void FillNestedValues(XRowInfo row, string key, object value, PropertyInfo? parentProperty, int depth, HashSet<object> visited)
    {
        var type = value.GetType();
        if (depth >= _configuration.RecursivePropertiesMaxDepth || type.IsPrimitive || type.IsEnum ||
            value is string or byte[] or decimal or DateTime or Guid || !visited.Add(value))
            return;

        try
        {
            if (value is IDictionary<string, object?> dictionary)
            {
                // Dictionary entries inherit the format of the nearest enclosing property.
                foreach (var (name, nested) in dictionary)
                    Bind(key + "." + name, nested, parentProperty);
                return;
            }

            const BindingFlags flags = BindingFlags.Instance | BindingFlags.Public;
            foreach (var property in type.GetProperties(flags))
            {
                var path = key + "." + property.Name;
                if (property.CanRead && property.GetIndexParameters().Length == 0 && IsUsed(path))
                    Bind(path, property.GetValue(value), property);
            }
            foreach (var field in type.GetFields(flags))
            {
                var path = key + "." + field.Name;
                if (IsUsed(path))
                    Bind(path, field.GetValue(value), null);
            }
        }
        finally
        {
            visited.Remove(value);
        }

        bool IsUsed(string path) => row.RequestedKeys.Contains(path) || row.Parents.Contains(path);

        void Bind(string path, object? nested, PropertyInfo? property)
        {
            if (nested is null or DBNull)
            {
                row.Values[path] = null;
                return;
            }

            if (row.RequestedKeys.Contains(path))
                row.Values[path] = GetFormattedValueWithImages(property, nested, nested.GetType());
            if (row.Parents.Contains(path))
                FillNestedValues(row, path, nested, property, depth + 1, visited);
        }
    }

    /// <summary>
    /// Hooks into the sheet processing pipeline to handle dynamic sheet generation based on template placeholders.
    /// If a sheet name matches a specific pattern and the corresponding input value is an enumerable,
    /// it generates multiple sheets based on the elements of the enumerable and returns true.
    /// </summary>
    [CreateSyncVersion]
    private async Task<(bool IsParametrized, int NewIndex)> TryExpandParametrizedSheetAsync(OpenXmlZip outputFileArchive, string originalSheetName, TemplateSharedStrings templateSharedStrings, int sheetIndex, List<(int Index, string Name)> allSheetInfos, ZipArchiveEntry templateSheet, IDictionary<string, object?> inputValues, CancellationToken cancellationToken = default)
    {
        // Use regex to match the sheet name to pattern "$PlaceholderName$"
        var match = ParametrizedSheetRegexImpl.Match(originalSheetName);

        // Check if the pattern matches, the placeholder exists in input values, and the value is an IEnumerable
        if (!match.Success ||
            !inputValues.TryGetValue(match.Groups[1].Value, out var subObj) || 
            subObj is not IEnumerable subIter)
        {
            return (false, sheetIndex);
        }

        // Extract the base sheet name from the template placeholder
        var baseSheetName = match.Groups[1].Value;
        var indexOffset = 0;

        // 1. Batch create all worksheet files
        foreach (var subRoot in subIter)
        {
            sheetIndex++;
            indexOffset++;

            // Clear internal state collections before processing each new sheet
            _xRowInfos.Clear();
            _xMergeCellInfos.Clear();
            _newXMergeCellInfos.Clear();
            _calcChainCellRefs.Clear();

            // Extract values for the current iteration item into a dictionary
            var subValues = _inputValueExtractor.ToValueDictionary(subRoot);

            // Define the internal path for the new sheet XML file
            var newSheetPath = $"xl/worksheets/sheet{sheetIndex}.xml";

            // Check if a custom "SheetName" was provided in the current item's values, or fallback base name + index
            var finalSheetName = subValues.TryGetValue("SheetName", out var customSheetName) && customSheetName is not null
                ? customSheetName.ToString()?.Trim() ?? $"{baseSheetName}{indexOffset}"
                : $"{baseSheetName}{sheetIndex}";

            // Only collect sheet info, do not call configuration methods yet
            allSheetInfos.Add((sheetIndex, finalSheetName));

            // Create the new worksheet entry in the output ZIP archive
            var newSheetEntry = outputFileArchive.ZipFile.CreateEntry(newSheetPath);
            var newSheetStream = await newSheetEntry.OpenAsync(cancellationToken).ConfigureAwait(false);
            await using var disposableSheetStream = newSheetStream.ConfigureAwait(false);

            // Generate the sheet content based on the template and current sub-values
            _currentSheetIndex = sheetIndex;
            await GenerateSheetByCreateModeAsync(templateSheet, newSheetStream, subValues, templateSharedStrings, cancellationToken: cancellationToken).ConfigureAwait(false);

            // Append calculation chain content for the newly created sheet
            _calcChainContent.Append(CalcChainHelper.GetCalcChainContent(_calcChainCellRefs, sheetIndex));
        }

        return (true, sheetIndex);
    }

    /// <summary>
    /// Adds worksheets to the workbook and register them int workbook.xml and workbook.xml.rels
    /// </summary>
    [CreateSyncVersion]
    private static async Task BatchAddSheetsToWorkbookAsync(ZipArchive outputZip, ZipArchive templateArchive, List<(int Index, string Name)> sheetInfos, bool removeCalcChainFromRels, CancellationToken cancellationToken)
    {
        // Load the workbook and its relationships from the template
        var relDoc = await LoadXmlAsync(templateArchive, ExcelFileNames.WorkbookRels, cancellationToken).ConfigureAwait(false);
        var wbDoc = await LoadXmlAsync(templateArchive, ExcelFileNames.Workbook, cancellationToken).ConfigureAwait(false);

        // 1. Clear all existing <sheet> elements in workbook.xml to rebuild a clean <sheets> container
        if (wbDoc.Root?.Element(SpreadsheetNs + "sheets") is { } sheetsPart)
        {
            // Directly remove child nodes, keeping the container and default namespaces 
            sheetsPart.Elements().Remove();
        }
        else
        {
            // If the original template lacks a sheets node, create a new one and append it to the root
            wbDoc.Root?.Add(new XElement(SpreadsheetNs + "sheets"));
        }

        // 2.  Clean up all relationship records pointing to worksheets in workbook.xml.rels
        if (relDoc.Root is { } relsRoot)
        {
            // Remove the calcChain relationship if the contents have been invalidated upstream
            if (removeCalcChainFromRels)
            {
                var calcChainRecord = relsRoot.Elements().FirstOrDefault(x => 
                    x.Attribute("Target")?.Value
                        .EndsWith("calcChain.xml", StringComparison.OrdinalIgnoreCase) is true
                );
                calcChainRecord?.Remove();
            }

            // Delete relationships of Type 'worksheet', preserving core relationships like sharedStrings/styles/theme
            var worksheetRels = relsRoot.Elements(PackageRelNs + "Relationship")
                .Where(r => r.Attribute("Type")?.Value == Schemas.SpreadsheetmlXmlWorksheetRelationship);

            // Remove the filtered worksheet relationships
            foreach (var rel in worksheetRels) 
                rel.Remove();

            // Batch add new relationship records for each generated sheet
            foreach (var sheet in sheetInfos)
            {
                relsRoot.Add(new XElement(PackageRelNs + "Relationship",
                    new XAttribute("Id", $"rIdSheet{sheet.Index}"),
                    new XAttribute("Type", Schemas.SpreadsheetmlXmlWorksheetRelationship),
                    new XAttribute("Target", $"worksheets/sheet{sheet.Index}.xml")));
            }
        }

        // Batch add new sheet definitions to the workbook
        var sheetsNode = wbDoc.Descendants(SpreadsheetNs + "sheets").FirstOrDefault();
        if (sheetsNode != null)
        {
            foreach (var sheet in sheetInfos)
            {
                sheetsNode.Add(new XElement(SpreadsheetNs + "sheet",
                    new XAttribute("name", sheet.Name),
                    new XAttribute("sheetId", sheet.Index),
                    new XAttribute(SpreadsheetRelNs + "id", $"rIdSheet{sheet.Index}")));
            }
        }

        // Save the modified xml entries
        await SaveXmlToZipAsync(outputZip, ExcelFileNames.WorkbookRels, relDoc, cancellationToken).ConfigureAwait(false);
        await SaveXmlToZipAsync(outputZip, ExcelFileNames.Workbook, wbDoc, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Parses the template to build a mapping from each sheet name to the corresponding xml path
    /// </summary>
    [CreateSyncVersion]
    private async Task<Dictionary<string, string>> GetSheetNameMapAsync(ZipArchive archive, CancellationToken cancellationToken = default)
    {
        Dictionary<string, string> nameToPath = [];
        Dictionary<string, string> ridToSheetPath = [];

        // 1. Read workbook.xml.rels to get the mapping of rId -> sheet path
        if (await LoadXmlAsync(archive, ExcelFileNames.WorkbookRels, cancellationToken).ConfigureAwait(false) is not { } relDoc)
            return [];

        foreach (var rel in relDoc.Descendants(PackageRelNs + "Relationship"))
        {
            if (rel.Attribute("Id")?.Value is { } rid)
            {
                var target = rel.Attribute("Target")?.Value;
                if (string.IsNullOrEmpty(rid) || string.IsNullOrEmpty(target)) 
                    continue;

                // Construct the full internal path (ensure forward slashes for consistency)
                var fullSheetPath = Path.Combine("xl", target).Replace("\\", "/").TrimStart('/');
                ridToSheetPath[rid] = fullSheetPath;
            }
        }

        // 2. Read workbook.xml to get the Real Sheet Name + rId mapping
        if (await LoadXmlAsync(archive, ExcelFileNames.Workbook, cancellationToken).ConfigureAwait(false) is not { } wbDoc)
            return [];

        foreach (var sheetNode in wbDoc.Descendants(SpreadsheetNs + "sheet"))
        {
            var realName = sheetNode.Attribute("name")?.Value.Trim();
            var rid = sheetNode.Attribute(SpreadsheetRelNs + "id")?.Value;
            if (string.IsNullOrEmpty(realName) || string.IsNullOrEmpty(rid))
                continue;

            // If the rId exists in our temporary mapping, link the XML path to the real name
            if (ridToSheetPath.TryGetValue(rid!, out var sheetPath))
            {
                // key: xml path, value: real sheet name
                nameToPath[sheetPath] = realName!;
            }
        }

        return nameToPath;
    }

    [CreateSyncVersion]
    private static async Task<XDocument> LoadXmlAsync(ZipArchive templateArchive, string path, CancellationToken cancellationToken)
    {
        var entry = templateArchive.GetEntry(path)!;
        var stream = await entry.OpenAsync(cancellationToken).ConfigureAwait(false);
        await using var disposableStream = stream.ConfigureAwait(false);

        return await XDocument.LoadAsync(stream, LoadOptions.None, cancellationToken).ConfigureAwait(false);
    }

    [CreateSyncVersion]
    private static async Task SaveXmlToZipAsync(ZipArchive outputZip, string path, XDocument doc, CancellationToken cancellationToken)
    {
        var newEntry = outputZip.CreateEntry(path);
        var stream = await newEntry.OpenAsync(cancellationToken).ConfigureAwait(false);
        await using var disposableStream = stream.ConfigureAwait(false);

        await doc.SaveAsync(stream, SaveOptions.None, cancellationToken).ConfigureAwait(false);
    }
}
