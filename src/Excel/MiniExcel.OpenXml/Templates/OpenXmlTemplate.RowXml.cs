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
    // Build the XML in memory and transfer completed blocks to the ZIP stream between rows.
    // This keeps I/O asynchronous without an await for each element and attribute.
    private sealed partial class SheetWriter : IDisposable
    {
        private const int BufferSize = 32 * 1024;
        private static readonly XmlWriterSettings Settings = new() { NamespaceHandling = NamespaceHandling.OmitDuplicates };
        private readonly Stream _stream;
        private readonly MemoryStream _buffer = new();
        private readonly XmlWriter _xml;

        public SheetWriter(Stream stream)
        {
            _stream = stream;
            _xml = XmlWriter.Create(_buffer, Settings);
        }

        public void StartWorksheet(XElement worksheet)
        {
            var prefix = worksheet.Attribute("xmlns") is { } declaration && declaration.Value != SpreadsheetNs.NamespaceName
                ? worksheet.GetPrefixOfNamespace(SpreadsheetNs) : null;
            _xml.WriteStartElement(prefix, "worksheet", Schemas.SpreadsheetmlXmlMain);
            WriteAttributes(worksheet);
        }

        private void WriteAttributes(XElement element)
        {
            // Declare prefixes before writing attributes such as mc:Ignorable. Otherwise the
            // writer can generate a second prefix for the same namespace.
            foreach (var attr in element.Attributes().OrderBy(a => !a.IsNamespaceDeclaration))
            {
                var (nsPrefix, ns) = attr is { IsNamespaceDeclaration: true, Name.LocalName: not "xmlns" }
                    ? ("xmlns", null as string)
                    : (null, attr.Name.NamespaceName);

                _xml.WriteAttributeString(nsPrefix, attr.Name.LocalName, ns, attr.Value);
            }
        }

        public void StartSheetData(XElement sheetData)
        {
            EnsureSpreadsheetPrefix(sheetData);
            var prefix = sheetData.Attribute("xmlns") is { } declaration && declaration.Value != SpreadsheetNs.NamespaceName
                ? sheetData.GetPrefixOfNamespace(SpreadsheetNs) : string.Empty;
            _xml.WriteStartElement(prefix, "sheetData", Schemas.SpreadsheetmlXmlMain);
            WriteAttributes(sheetData);
        }

        public void WriteDrawingReference(string? prefix, int sheetIndex)
        {
            // Let the writer declare r locally if it is missing from the worksheet.
            _xml.WriteStartElement(prefix, "drawing", Schemas.SpreadsheetmlXmlMain);
            _xml.WriteAttributeString("r", "id", Schemas.SpreadsheetmlXmlRelationships, $"rDrawing{sheetIndex}");
            _xml.WriteEndElement();
        }

        public void EndElement() => _xml.WriteEndElement();

        [CreateSyncVersion]
        public async Task WriteElementAsync(XElement element, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            element.WriteTo(_xml);
            if (_buffer.Length >= BufferSize)
                await DrainAsync(cancellationToken).ConfigureAwait(false);
        }

        [CreateSyncVersion]
        public async Task WriteRawAsync(string xml, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            _xml.WriteRaw(xml);
            if (_buffer.Length >= BufferSize)
                await DrainAsync(cancellationToken).ConfigureAwait(false);
        }

        [CreateSyncVersion]
        public async Task FlushAsync(CancellationToken cancellationToken)
        {
            _xml.Flush();
            await DrainAsync(cancellationToken).ConfigureAwait(false);
        }

        [CreateSyncVersion]
        private async Task DrainAsync(CancellationToken cancellationToken)
        {
            _buffer.Position = 0;
            await _buffer.CopyToAsync(_stream, BufferSize, cancellationToken).ConfigureAwait(false);
            _buffer.SetLength(0);
        }

        public void Dispose()
        {
            _xml.Dispose();
            _buffer.Dispose();
        }
    }

    // A local default namespace can displace SpreadsheetML on the row or an individual cell.
    private static void EnsureSpreadsheetPrefix(XElement element)
    {
        if (element.Attribute("xmlns") is { } ns && ns.Value != SpreadsheetNs.NamespaceName && element.GetPrefixOfNamespace(SpreadsheetNs) is null)
            element.Add(new XAttribute(XNamespace.Xmlns + GetUnusedPrefix(element), Schemas.SpreadsheetmlXmlMain));
    }

    private static string GetUnusedPrefix(XElement element)
    {
        var prefix = "x";
        for (var i = 1; element.GetNamespaceOfPrefix(prefix) is not null; i++)
            prefix = "x" + i;

        return prefix;
    }
}
