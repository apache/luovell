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
    [CreateSyncVersion]
    public async Task MergeSameCellsAsync(string path, CancellationToken cancellationToken = default)
    {
        var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        await using var disposableStream = stream.ConfigureAwait(false);

        await MergeSameCellsImplAsync(stream, cancellationToken).ConfigureAwait(false);
    }

    [CreateSyncVersion]
    public async Task MergeSameCellsAsync(byte[] fileInBytes, CancellationToken cancellationToken = default)
    {
        var stream = new MemoryStream(fileInBytes);
        await using var disposableStream = stream.ConfigureAwait(false);

        await MergeSameCellsImplAsync(stream, cancellationToken).ConfigureAwait(false);
    }

    [CreateSyncVersion]
    private async Task MergeSameCellsImplAsync(Stream stream, CancellationToken cancellationToken = default)
    {
        await stream.CopyToAsync(_outputFileStream
#if NET
            , cancellationToken
#endif
        ).ConfigureAwait(false);

        ThrowHelper.ThrowIfInvalidOpenXml(_outputFileStream);
        var archive = await OpenXmlZip.CreateAsync(_outputFileStream, mode: ZipArchiveMode.Update, false, Encoding.UTF8, true, cancellationToken).ConfigureAwait(false);
        await using  var disposableArchive = archive.ConfigureAwait(false);

        var sharedEntry = archive.GetEntry(ExcelFileNames.SharedStrings);
        using var sharedStrings = new TemplateSharedStrings(sharedEntry, _configuration);
        await ReadTemplateSharedStringsAsync(sharedEntry, sharedStrings, cancellationToken).ConfigureAwait(false);

        //read all xlsx sheets
        var sheets = archive.ZipFile.Entries.Where(w =>
            w.FullName.TrimStart('/').StartsWith(ExcelFileNames.WorksheetBase, StringComparison.OrdinalIgnoreCase)
        ).ToList();

        foreach (var sheet in sheets)
        {
            // XRowInfos musy be cleared for every sheet or it'll cause duplicates
            _xRowInfos.Clear();
            _xMergeCellInfos.Clear();
            _newXMergeCellInfos.Clear();
            _calcChainCellRefs.Clear();

            var entry = archive.ZipFile.CreateEntry(sheet.FullName);

            var sheetStream = await sheet.OpenAsync(cancellationToken).ConfigureAwait(false);
            await using var disposableSheetStream = sheetStream.ConfigureAwait(false);

            var zipStream = await entry.OpenAsync(cancellationToken).ConfigureAwait(false);
            await using var disposableZipStream = zipStream.ConfigureAwait(false);

            await GenerateSheetByUpdateModeAsync(sheet, zipStream, sheetStream, sharedStrings, cancellationToken).ConfigureAwait(false);
        }
    }
}
