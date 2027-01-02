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
    private const string TablePath = "xl/pivotTables/pivotTable1.xml";
    private const string CachePath = "xl/pivotCache/pivotCacheDefinition1.xml";
    private const string RecordsPath = "xl/pivotCache/pivotCacheRecords1.xml";

    [CreateSyncVersion]
    private static async Task AddPivotTableAsync(ZipArchive archive, OpenXmlPivotTable options, CancellationToken cancellationToken)
    {
        var workbook = await LoadXmlAsync(archive, ExcelFileNames.Workbook, cancellationToken).ConfigureAwait(false);
        var root = workbook.Root!;
        if (root.Element(SpreadsheetNs + "pivotCaches") is not null || archive.Entries.Any(entry =>
                entry.FullName.StartsWith("xl/pivotTables/", StringComparison.OrdinalIgnoreCase) ||
                entry.FullName.StartsWith("xl/pivotCache/", StringComparison.OrdinalIgnoreCase)))
            throw new NotSupportedException("The template already contains a pivot table or cache.");

        // RenderTemplate assigns matching sheet IDs and part numbers, including expanded sheets.
        var sheets = root.Element(SpreadsheetNs + "sheets")!;
        var source = FindSheet(sheets, options.SourceSheet)
            ?? throw new ArgumentException($"Pivot source worksheet '{options.SourceSheet}' does not exist.");
        var sourcePath = ExcelFileNames.Worksheet((int)source.Attribute("sheetId")!);
        var sourceSheet = await LoadXmlAsync(archive, sourcePath, cancellationToken).ConfigureAwait(false);
        var data = new PivotTableData(sourceSheet.Root!.Element(SpreadsheetNs + "sheetData")!, options.SourceRange, cancellationToken);
        var rels = await LoadXmlAsync(archive, ExcelFileNames.WorkbookRels, cancellationToken).ConfigureAwait(false);
        var types = await LoadXmlAsync(archive, ExcelFileNames.ContentTypes, cancellationToken).ConfigureAwait(false);
        var name = options.DestinationSheet ?? options.SourceSheet;
        var destination = FindSheet(sheets, name);
        int destinationId;
        XDocument report;
        if (destination is null)
        {
            ThrowHelper.ThrowIfInvalidSheetName(name);
            if (string.IsNullOrWhiteSpace(name) || name.Contains(':') || name[0] == '\'' || name[name.Length - 1] == '\'')
                throw new ArgumentException($"Invalid pivot worksheet name '{name}'.");
            destinationId = sheets.Elements(SpreadsheetNs + "sheet").Max(sheet => (int)sheet.Attribute("sheetId")!) + 1;
            var id = AddRelationship(rels, "worksheet", $"worksheets/sheet{destinationId}.xml");
            sheets.Add(new XElement(SpreadsheetNs + "sheet", new XAttribute("name", name),
                new XAttribute("sheetId", destinationId), new XAttribute(SpreadsheetRelNs + "id", id)));
            AddPivotContentType(types.Root!, ExcelFileNames.Worksheet(destinationId), "worksheet");
            report = new XDocument(new XElement(SpreadsheetNs + "worksheet", new XElement(SpreadsheetNs + "sheetData")));
        }
        else
        {
            destinationId = (int)destination.Attribute("sheetId")!;
            report = destination == source ? sourceSheet :
                await LoadXmlAsync(archive, ExcelFileNames.Worksheet(destinationId), cancellationToken).ConfigureAwait(false);
        }
        var location = data.WriteReport(report.Root!, options.DestinationCell, cancellationToken);

        var cacheId = AddRelationship(rels, "pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml");
        var caches = new XElement(SpreadsheetNs + "pivotCaches", new XElement(SpreadsheetNs + "pivotCache",
            new XAttribute("cacheId", 1), new XAttribute(SpreadsheetRelNs + "id", cacheId)));
        // In CT_Workbook pivotCaches follows customWorkbookViews and precedes smart-tag and extension data.
        var following = root.Elements().FirstOrDefault(element => element.Name.LocalName is
            "smartTagPr" or "smartTagTypes" or "webPublishing" or "fileRecoveryPr" or "webPublishObjects" or "extLst");
        if (following is null)
            root.Add(caches);
        else
            following.AddBeforeSelf(caches);

        var sheetRelsPath = ExcelFileNames.SheetRels(destinationId);
        var sheetRels = archive.GetEntry(sheetRelsPath) is null ? NewRelationships() :
            await LoadXmlAsync(archive, sheetRelsPath, cancellationToken).ConfigureAwait(false);
        AddRelationship(sheetRels, "pivotTable", "../pivotTables/pivotTable1.xml");
        var tableRels = NewRelationships();
        AddRelationship(tableRels, "pivotCacheDefinition", "../pivotCache/pivotCacheDefinition1.xml");
        var cacheRels = NewRelationships();
        AddRelationship(cacheRels, "pivotCacheRecords", "pivotCacheRecords1.xml");

        AddPivotContentType(types.Root!, TablePath, "pivotTable");
        AddPivotContentType(types.Root!, CachePath, "pivotCacheDefinition");
        AddPivotContentType(types.Root!, RecordsPath, "pivotCacheRecords");

        var parts = new Dictionary<string, XDocument>
        {
            [ExcelFileNames.Workbook] = workbook,
            [ExcelFileNames.WorkbookRels] = rels,
            [ExcelFileNames.ContentTypes] = types,
            [ExcelFileNames.Worksheet(destinationId)] = report,
            [sheetRelsPath] = sheetRels,
            [TablePath] = data.TableDefinition(location),
            [CachePath] = data.CacheDefinition(source.Attribute("name")!.Value, options.SourceRange.ToUpperInvariant()),
            [RecordsPath] = data.CacheRecords(),
            ["xl/pivotTables/_rels/pivotTable1.xml.rels"] = tableRels,
            ["xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels"] = cacheRels
        };
        foreach (var (path, document) in parts)
        {
            archive.GetEntry(path)?.Delete();
            await SaveXmlToZipAsync(archive, path, document, cancellationToken).ConfigureAwait(false);
        }
    }

    private static XElement? FindSheet(XElement sheets, string name) =>
        sheets.Elements(SpreadsheetNs + "sheet").FirstOrDefault(
            element => string.Equals((string?)element.Attribute("name"), name, StringComparison.OrdinalIgnoreCase));

    private static XDocument NewRelationships() => new(new XElement(PackageRelNs + "Relationships"));

    private static string AddRelationship(XDocument document, string type, string target)
    {
        var root = document.Root!;
        var ids = new HashSet<string>(root.Elements().Select(element => element.Attribute("Id")!.Value));
        var index = 1;
        while (ids.Contains($"rId{index}"))
            index++;
        var id = $"rId{index}";
        root.Add(new XElement(PackageRelNs + "Relationship", new XAttribute("Id", id),
            new XAttribute("Type", $"{SpreadsheetRelNs}/{type}"), new XAttribute("Target", target)));
        return id;
    }

    private static void AddPivotContentType(XElement types, string path, string type)
    {
        types.Add(new XElement(types.Name.Namespace + "Override", new XAttribute("PartName", "/" + path),
            new XAttribute("ContentType", $"application/vnd.openxmlformats-officedocument.spreadsheetml.{type}+xml")));
    }
}
