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
    private static readonly XNamespace CompatibilityNs = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    // Read the context before advancing to individual si elements. Prefixes in MC
    // attribute values are ordinary strings and won't be repaired by an XML writer.
    private static XElement ReadSharedStringContext(XmlReader reader)
    {
        var context = new XElement(SpreadsheetNs + "sst");
        while (reader.MoveToNextAttribute())
        {
            if (reader.Prefix == "xmlns")
                context.SetAttributeValue(XNamespace.Xmlns + reader.LocalName, reader.Value);
            else if (reader.NamespaceURI == CompatibilityNs.NamespaceName)
                context.SetAttributeValue(CompatibilityNs + reader.LocalName, reader.Value);
        }
        reader.MoveToElement();
        return context;
    }

    // The source stays attached to the template's bindings. Copy only after rendering
    // this row, so a blank, number or formula never reuses another row's annotations.
    private static XElement CopyMetadata(XElement inline, XName name)
    {
        var result = new XElement(name);
        CopyFrom(inline);
        return result;

        void CopyFrom(XElement source)
        {
            CopyCompatibility(source, result);
            foreach (var attribute in source.Attributes())
            {
                if (attribute.IsNamespaceDeclaration || attribute.Name.Namespace == CompatibilityNs ||
                    attribute.Name == XNamespace.Xml + "space" ||
                    attribute.Name.Namespace == XNamespace.None && source.Name.LocalName is not ("is" or "t"))
                    continue;
                result.SetAttributeValue(attribute.Name, attribute.Value);
            }
            foreach (var node in source.Nodes())
            {
                if (node is XElement child && child.Name.Namespace == SpreadsheetNs)
                    CopyFrom(child);
                else if (node is XElement or XComment or XProcessingInstruction)
                    result.Add(node);
            }
        }
    }

    private static void CopyCompatibility(XElement source, XElement target)
    {
        foreach (var declaration in source.Attributes().Where(a => a.Name.Namespace == XNamespace.Xmlns))
        {
            if (declaration.Value != SpreadsheetNs.NamespaceName)
                Declare(declaration.Name.LocalName, declaration.Value);
        }

        foreach (var attribute in source.Attributes().Where(a => a.Name.Namespace == CompatibilityNs))
        {
            var existing = (string?)target.Attribute(attribute.Name) ?? "";
            var values = existing.Split([' '], StringSplitOptions.RemoveEmptyEntries)
                .Concat(attribute.Value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Select(MapPrefix));
            target.SetAttributeValue(attribute.Name, string.Join(" ", values.Distinct()));
        }

        string MapPrefix(string token)
        {
            var colon = token.IndexOf(':');
            var prefix = colon < 0 ? token : token[..colon];
            var ns = source.GetNamespaceOfPrefix(prefix);
            return ns is null ? token : Declare(prefix, ns) + token[prefix.Length..];
        }

        string Declare(string prefix, XNamespace ns)
        {
            if (target.GetNamespaceOfPrefix(prefix) is { } bound && bound != ns)
                prefix = target.GetPrefixOfNamespace(ns) ?? GetUnusedPrefix(target);
            target.SetAttributeValue(XNamespace.Xmlns + prefix, ns.NamespaceName);
            return prefix;
        }
    }
}
