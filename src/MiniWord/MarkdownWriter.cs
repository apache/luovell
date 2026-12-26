namespace MiniSoftware
{
    using DocumentFormat.OpenXml;
    using DocumentFormat.OpenXml.Packaging;
    using DocumentFormat.OpenXml.Wordprocessing;
    using System;
    using System.Globalization;
    using System.Linq;
    using System.Text.RegularExpressions;

    internal sealed class MarkdownWriter
    {
        private static readonly Regex Heading = new Regex(@"^(#{1,6})\s+(.+)$");
        private static readonly Regex ListItem = new Regex(@"^(?:[-+*]|([0-9]{1,9})\.)\s+(.+)$");
        private static readonly Regex Divider = new Regex(@"^:?-{3,}:?$");
        private static readonly Regex Inline = new Regex(
            @"(?<!!)\[(?<label>[^\[\]]+)\]\((?<url>[^()\s]+)\)" +
            @"|\*\*(?<bold>[^*]+)\*\*|(?<!\w)__(?<bold>[^_]+)__(?!\w)" +
            @"|(?<!\*)\*(?!\s)(?<italic>[^*]+)(?<!\s)\*(?!\*)" +
            @"|(?<!\w)_(?!\s)(?<italic>[^_]+)(?<!\s)_(?!\w)");

        private readonly MainDocumentPart part;
        private readonly Body body = new Body();
        private int listId;

        internal MarkdownWriter(MainDocumentPart part)
        {
            this.part = part;
            part.Document = new Document(body);
        }

        internal void Write(string markdown)
        {
            var lines = markdown.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            Paragraph paragraph = null;
            for (var i = 0; i < lines.Length; i++)
            {
                var line = lines[i].Trim();
                if (line.Length == 0 || TryWriteTable(lines, ref i))
                {
                    paragraph = null;
                    continue;
                }

                var heading = Heading.Match(line);
                if (heading.Success)
                {
                    var style = HeadingStyle(heading.Groups[1].Length);
                    body.Append(CreateParagraph(heading.Groups[2].Value, new ParagraphProperties(style)));
                    paragraph = null;
                    continue;
                }

                var item = ListItem.Match(line);
                if (item.Success)
                {
                    WriteList(lines, ref i, item);
                    paragraph = null;
                    continue;
                }

                if (paragraph == null)
                    paragraph = body.AppendChild(new Paragraph());
                else
                    paragraph.Append(TextRun(" "));
                AppendInline(paragraph, line);
            }

            if (!body.HasChildren)
                body.Append(new Paragraph());
        }

        private ParagraphStyleId HeadingStyle(int level)
        {
            if (part.StyleDefinitionsPart == null)
            {
                var styles = new Styles();
                part.AddNewPart<StyleDefinitionsPart>().Styles = styles;
                var sizes = new[] { "40", "34", "30", "26", "24", "22" };
                for (var i = 0; i < sizes.Length; i++)
                {
                    styles.Append(new Style(
                        new StyleName { Val = "heading " + (i + 1) },
                        new StyleParagraphProperties(new KeepNext(), new OutlineLevel { Val = i }),
                        new StyleRunProperties(new Bold(), new FontSize { Val = sizes[i] }))
                    {
                        Type = StyleValues.Paragraph,
                        StyleId = "Heading" + (i + 1)
                    });
                }
            }
            return new ParagraphStyleId { Val = "Heading" + level };
        }

        private void WriteList(string[] lines, ref int index, Match item)
        {
            var start = item.Groups[1];
            StartList(start.Success ? int.Parse(start.Value, CultureInfo.InvariantCulture) : (int?)null);
            while (true)
            {
                var numbering = new NumberingProperties(new NumberingLevelReference { Val = 0 },
                    new NumberingId { Val = listId });
                body.Append(CreateParagraph(item.Groups[2].Value, new ParagraphProperties(numbering)));
                if (index + 1 == lines.Length) break;

                item = ListItem.Match(lines[index + 1].Trim());
                if (!item.Success || item.Groups[1].Success != start.Success) break;
                index++;
            }
        }

        private void StartList(int? start)
        {
            if (part.NumberingDefinitionsPart == null)
            {
                part.AddNewPart<NumberingDefinitionsPart>().Numbering = new Numbering(
                    ListDefinition(0, NumberFormatValues.Bullet, "•"),
                    ListDefinition(1, NumberFormatValues.Decimal, "%1."));
            }

            var instance = new NumberingInstance(new AbstractNumId { Val = start.HasValue ? 1 : 0 })
            {
                NumberID = ++listId
            };
            if (start.HasValue)
                instance.Append(new LevelOverride(new StartOverrideNumberingValue { Val = start.Value }) { LevelIndex = 0 });
            part.NumberingDefinitionsPart.Numbering.Append(instance);
        }

        private static AbstractNum ListDefinition(int id, NumberFormatValues format, string marker)
        {
            var level = new Level(new StartNumberingValue { Val = 1 }, new NumberingFormat { Val = format },
                new LevelText { Val = marker },
                new PreviousParagraphProperties(new Indentation { Left = "720", Hanging = "360" })) { LevelIndex = 0 };
            return new AbstractNum(level) { AbstractNumberId = id };
        }

        private bool TryWriteTable(string[] lines, ref int index)
        {
            if (index + 1 == lines.Length || !lines[index].Contains("|"))
                return false;

            var header = Cells(lines[index]);
            var divider = Cells(lines[index + 1]);
            if (header.Length < 2 || header.Length != divider.Length || !divider.All(cell => Divider.IsMatch(cell)))
                return false;

            var grid = new TableGrid();
            for (var column = 0; column < header.Length; column++)
                grid.Append(new GridColumn());
            var borders = new TableBorders(
                new TopBorder { Val = BorderValues.Single }, new LeftBorder { Val = BorderValues.Single },
                new BottomBorder { Val = BorderValues.Single }, new RightBorder { Val = BorderValues.Single },
                new InsideHorizontalBorder { Val = BorderValues.Single }, new InsideVerticalBorder { Val = BorderValues.Single });
            var table = body.AppendChild(new Table(new TableProperties(borders), grid));
            table.Append(CreateRow(header, true));
            index++;
            while (index + 1 < lines.Length && lines[index + 1].Contains("|"))
            {
                var cells = Cells(lines[index + 1]);
                if (cells.Length != header.Length) break;
                table.Append(CreateRow(cells, false));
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

        private TableRow CreateRow(string[] cells, bool header)
        {
            var row = new TableRow();
            if (header)
                row.Append(new TableRowProperties(new TableHeader()));
            foreach (var cell in cells)
            {
                var paragraph = CreateParagraph(cell);
                if (header)
                {
                    foreach (var run in paragraph.Descendants<Run>())
                        run.RunProperties.Bold = new Bold();
                }
                row.Append(new TableCell(paragraph));
            }
            return row;
        }

        private Paragraph CreateParagraph(string text, ParagraphProperties properties = null)
        {
            var paragraph = new Paragraph { ParagraphProperties = properties };
            AppendInline(paragraph, text);
            return paragraph;
        }

        private void AppendInline(Paragraph paragraph, string text)
        {
            var offset = 0;
            foreach (Match match in Inline.Matches(text))
            {
                if (match.Index > offset)
                    paragraph.Append(TextRun(text.Substring(offset, match.Index - offset)));

                paragraph.Append(FormatInline(match));
                offset = match.Index + match.Length;
            }
            if (offset < text.Length)
                paragraph.Append(TextRun(text.Substring(offset)));
        }

        private OpenXmlElement FormatInline(Match match)
        {
            if (match.Groups["bold"].Success)
                return TextRun(match.Groups["bold"].Value, new Bold());
            if (match.Groups["italic"].Success)
                return TextRun(match.Groups["italic"].Value, new Italic());

            if (!Uri.TryCreate(match.Groups["url"].Value, UriKind.Absolute, out var uri) ||
                (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps))
                return TextRun(match.Value);

            var link = part.AddHyperlinkRelationship(uri, true);
            var label = TextRun(match.Groups["label"].Value, new Color { Val = "0563C1" },
                new Underline { Val = UnderlineValues.Single });
            return new Hyperlink(label) { Id = link.Id };
        }

        private static Run TextRun(string text, params OpenXmlElement[] formatting)
        {
            return new Run(new RunProperties(formatting), new Text(text) { Space = SpaceProcessingModeValues.Preserve });
        }
    }
}
