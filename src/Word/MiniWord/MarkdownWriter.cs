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

namespace Apache.Luovell
{
    using System;
    using System.Collections.Generic;
    using System.Globalization;
    using System.IO;
    using System.Linq;
    using System.Text.RegularExpressions;
    using System.Xml.Linq;

    internal sealed class MarkdownWriter
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly Regex Heading = new Regex(@"^(#{1,6})\s+(.+)$");
        private static readonly Regex ListItem = new Regex(@"^(?:[-+*]|([0-9]{1,9})\.)\s+(.+)$");
        private static readonly Regex Divider = new Regex(@"^:?-{3,}:?$");
        private static readonly Regex Inline = new Regex(
            // Push and pop inner parentheses so only an unmatched ')' can end the link.
            @"(?<!!)\[(?<label>[^\[\]]+)\]\((?<url>(?:[^()\s]|(?<open>\()|(?<-open>\)))+)(?(open)(?!))\)" +
            @"|\*\*(?!\s)(?<bold>[^*]+)(?<!\s)\*\*" +
            @"|(?<!\w)__(?!\s)(?<bold>(?:[^_]|_(?!_))+)(?<!\s)__(?!\w)" +
            @"|(?<!\*)\*(?!\s)(?<italic>[^*]+)(?<!\s)\*(?!\*)" +
            @"|(?<!\w)_(?!\s)(?<italic>[^_]+)(?<!\s)_(?!\w)");

        private readonly MiniWordPackage package = new MiniWordPackage();
        private readonly XElement body = new XElement(W + "body");
        private readonly List<string> paragraphLines = new List<string>();
        private readonly MiniWordPart part;
        private XElement styles;
        private XElement numbering;
        private int listId;

        internal MarkdownWriter()
        {
            part = new MiniWordPart("word/document.xml", new XDocument(
                new XElement(W + "document", new XAttribute(XNamespace.Xmlns + "w", W), body)));
        }

        internal void Write(Stream stream, string markdown)
        {
            var lines = markdown.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            for (var i = 0; i < lines.Length; i++)
            {
                var line = lines[i].Trim();
                if (line.Length == 0)
                {
                    FlushParagraph();
                    continue;
                }
                if (TryWriteTable(lines, ref i))
                    continue;

                var heading = Heading.Match(line);
                if (heading.Success)
                {
                    FlushParagraph();
                    var style = HeadingStyle(heading.Groups[1].Length);
                    body.Add(CreateParagraph(heading.Groups[2].Value, style));
                    continue;
                }

                var item = ListItem.Match(line);
                if (item.Success)
                {
                    FlushParagraph();
                    WriteList(lines, ref i, item);
                    continue;
                }

                paragraphLines.Add(line);
            }
            FlushParagraph();

            if (!body.HasElements)
                body.Add(new XElement(W + "p"));

            package.CreateDocument(part, styles, numbering);
            package.Save(stream);
        }

        private void FlushParagraph()
        {
            if (paragraphLines.Count == 0)
                return;

            body.Add(CreateParagraph(string.Join(" ", paragraphLines)));
            paragraphLines.Clear();
        }

        private static XElement Property(string name, object value)
        {
            return new XElement(W + name, new XAttribute(W + "val", value));
        }

        private XElement HeadingStyle(int level)
        {
            if (styles == null)
            {
                styles = new XElement(W + "styles", new XAttribute(XNamespace.Xmlns + "w", W));
                var sizes = new[] { 40, 34, 30, 26, 24, 22 };
                for (var i = 0; i < sizes.Length; i++)
                {
                    styles.Add(new XElement(W + "style",
                        new XAttribute(W + "type", "paragraph"), new XAttribute(W + "styleId", "Heading" + (i + 1)),
                        Property("name", "heading " + (i + 1)),
                        new XElement(W + "pPr", new XElement(W + "keepNext"), Property("outlineLvl", i)),
                        new XElement(W + "rPr", new XElement(W + "b"), Property("sz", sizes[i]))));
                }
            }
            return Property("pStyle", "Heading" + level);
        }

        private void WriteList(string[] lines, ref int index, Match item)
        {
            var start = item.Groups[1];
            if (numbering == null)
            {
                numbering = new XElement(W + "numbering", new XAttribute(XNamespace.Xmlns + "w", W),
                    ListDefinition(0, "bullet", "•"), ListDefinition(1, "decimal", "%1."));
            }

            var instance = new XElement(W + "num", new XAttribute(W + "numId", ++listId),
                Property("abstractNumId", start.Success ? 1 : 0));
            if (start.Success)
            {
                instance.Add(new XElement(W + "lvlOverride", new XAttribute(W + "ilvl", 0),
                    Property("startOverride", int.Parse(start.Value, CultureInfo.InvariantCulture))));
            }
            numbering.Add(instance);

            while (true)
            {
                var properties = new XElement(W + "numPr", Property("ilvl", 0), Property("numId", listId));
                body.Add(CreateParagraph(item.Groups[2].Value, properties));
                if (index + 1 == lines.Length) break;

                item = ListItem.Match(lines[index + 1].Trim());
                if (!item.Success || item.Groups[1].Success != start.Success) break;
                index++;
            }
        }

        private static XElement ListDefinition(int id, string format, string marker)
        {
            var indent = new XElement(W + "ind", new XAttribute(W + "left", 720), new XAttribute(W + "hanging", 360));
            var level = new XElement(W + "lvl", new XAttribute(W + "ilvl", 0),
                Property("start", 1), Property("numFmt", format), Property("lvlText", marker),
                new XElement(W + "pPr", indent));
            return new XElement(W + "abstractNum", new XAttribute(W + "abstractNumId", id), level);
        }

        private bool TryWriteTable(string[] lines, ref int index)
        {
            if (index + 1 == lines.Length || !lines[index].Contains("|"))
                return false;

            var header = Cells(lines[index]);
            var divider = Cells(lines[index + 1]);
            if (header.Length < 2 || header.Length != divider.Length || !divider.All(cell => Divider.IsMatch(cell)))
                return false;

            FlushParagraph();
            var grid = new XElement(W + "tblGrid", header.Select(cell => new XElement(W + "gridCol")));
            var edges = new[] { "top", "left", "bottom", "right", "insideH", "insideV" };
            var borders = new XElement(W + "tblBorders", edges.Select(edge => Property(edge, "single")));
            var table = new XElement(W + "tbl", new XElement(W + "tblPr", borders), grid, CreateRow(header, true));
            body.Add(table);
            index++;
            while (index + 1 < lines.Length && lines[index + 1].Contains("|"))
            {
                var cells = Cells(lines[index + 1]);
                if (cells.Length != header.Length) break;
                table.Add(CreateRow(cells, false));
                index++;
            }
            return true;
        }

        private static string[] Cells(string line)
        {
            line = line.Trim();
            if (line.StartsWith("|", StringComparison.Ordinal)) line = line.Substring(1);
            if (line.EndsWith("|", StringComparison.Ordinal)) line = line.Substring(0, line.Length - 1);
            return line.Split('|').Select(cell => cell.Trim()).ToArray();
        }

        private XElement CreateRow(string[] cells, bool header)
        {
            var row = new XElement(W + "tr");
            if (header)
                row.Add(new XElement(W + "trPr", new XElement(W + "tblHeader")));
            foreach (var cell in cells)
            {
                var paragraph = CreateParagraph(cell);
                if (header)
                {
                    foreach (var properties in paragraph.Descendants(W + "rPr"))
                    {
                        if (properties.Element(W + "b") == null)
                            properties.AddFirst(new XElement(W + "b"));
                    }
                }
                row.Add(new XElement(W + "tc", paragraph));
            }
            return row;
        }

        private XElement CreateParagraph(string text, XElement property = null)
        {
            var paragraph = new XElement(W + "p");
            if (property != null)
                paragraph.Add(new XElement(W + "pPr", property));
            AppendInline(paragraph, text);
            return paragraph;
        }

        private void AppendInline(XElement paragraph, string text)
        {
            var offset = 0;
            foreach (Match match in Inline.Matches(text))
            {
                if (match.Index > offset)
                    paragraph.Add(TextRun(text.Substring(offset, match.Index - offset)));

                paragraph.Add(FormatInline(match));
                offset = match.Index + match.Length;
            }
            if (offset < text.Length)
                paragraph.Add(TextRun(text.Substring(offset)));
        }

        private XElement FormatInline(Match match)
        {
            if (match.Groups["bold"].Success)
                return TextRun(match.Groups["bold"].Value, new XElement(W + "b"));
            if (match.Groups["italic"].Success)
                return TextRun(match.Groups["italic"].Value, new XElement(W + "i"));

            if (!Uri.TryCreate(match.Groups["url"].Value, UriKind.Absolute, out var uri) ||
                (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps))
                return TextRun(match.Value);

            var id = package.AddHyperlink(part, uri.AbsoluteUri);
            var label = TextRun(match.Groups["label"].Value, Property("color", "0563C1"), Property("u", "single"));
            return new XElement(W + "hyperlink", new XAttribute(part.OfficeRelationshipNamespace + "id", id), label);
        }

        private static XElement TextRun(string text, params XElement[] formatting)
        {
            return new XElement(W + "r", new XElement(W + "rPr", formatting),
                new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text));
        }
    }
}
