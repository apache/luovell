namespace Apache.Luovell
{
    using Extensions;
    using System;
    using System.Collections;
    using System.Collections.Generic;
    using System.IO;
    using System.Linq;
    using System.Text.RegularExpressions;
    using System.Threading;
    using System.Threading.Tasks;
    using System.Xml.Linq;

    public static partial class MiniWord
    {
        private static readonly XNamespace WordNamespace =
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        private static readonly XNamespace RelationshipNamespace =
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        private static readonly XNamespace DrawingNamespace =
            "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";

        private static readonly XNamespace DrawingMainNamespace =
            "http://schemas.openxmlformats.org/drawingml/2006/main";

        private static readonly XNamespace PictureNamespace =
            "http://schemas.openxmlformats.org/drawingml/2006/picture";

        private static void SaveAsByTemplateImpl(
            Stream stream,
            byte[] template,
            Dictionary<string, object> data)
        {
            SaveAsByTemplateImplAsync(stream, template, data).GetAwaiter().GetResult();
        }

        private static async Task SaveAsByTemplateImplAsync(
            Stream stream,
            byte[] template,
            Dictionary<string, object> data,
            CancellationToken token = default(CancellationToken))
        {
            var package = MiniWordPackage.Open(template);
            var mainPart = package.GetMainDocumentPart();
            var parts = package.GetHeaderAndFooterParts(mainPart).ToList();
            parts.Add(mainPart);

            foreach (var part in parts)
            {
                var root = part.Document.Root;
                if (root == null)
                {
                    continue;
                }

                Generate(root, package, part, data);
                package.UpdatePart(part);
            }

            var result = package.Save();
            await stream.WriteAsync(result, 0, result.Length, token).ConfigureAwait(false);
        }

        private static void Generate(
            XElement xmlElement,
            MiniWordPackage package,
            MiniWordPart part,
            Dictionary<string, object> tags)
        {
            AvoidSplitTagText(xmlElement);
            ReplaceForeachStatements(xmlElement, package, part, tags);

            var tables = xmlElement.Descendants(WordNamespace + "tbl")
                .Where(x => GetInnerText(x).Contains("{{"))
                .ToArray();

            foreach (var table in tables)
            {
                GenerateTable(table, package, part, tags);
            }

            ReplaceIfStatements(xmlElement, tags);
            ReplaceText(xmlElement, package, part, tags);
        }

        private static void GenerateTable(
            XElement table,
            MiniWordPackage package,
            MiniWordPart part,
            Dictionary<string, object> tags)
        {
            var rows = table.Descendants(WordNamespace + "tr").ToArray();

            foreach (var row in rows)
            {
                var innerText = GetInnerText(row)
                    .Replace("{{foreach", "")
                    .Replace("endforeach}}", "")
                    .Replace("{{if(", "")
                    .Replace(")if", "")
                    .Replace("endif}}", "");

                var matches = Regex.Matches(innerText, "(?<={{).*?\\..*?(?=}})")
                    .Cast<Match>()
                    .GroupBy(x => x.Value)
                    .Select(x => x.First().Value)
                    .ToArray();

                if (matches.Length > 0)
                {
                    var listLevelKeys = matches
                        .Select(x => x.Substring(0, x.LastIndexOf('.')))
                        .Distinct()
                        .ToArray();

                    if (listLevelKeys.Length > 2)
                    {
                        throw new NotSupportedException(
                            "MiniWord doesn't support more than 2 list in same row");
                    }

                    var tagObject = GetObjVal(tags, listLevelKeys[0]);
                    if (tagObject == null)
                    {
                        continue;
                    }

                    var values = tagObject as IEnumerable;
                    if (values == null)
                    {
                        var valuesByKey = new Dictionary<string, object>();
                        foreach (var property in tagObject.GetType().GetProperties())
                        {
                            valuesByKey[listLevelKeys[0] + "." + property.Name] =
                                property.GetValue(tagObject);
                        }

                        ReplaceIfStatements(row, tags: tagObject.ToDictionary());
                        ReplaceText(row, package, part, valuesByKey);
                        continue;
                    }

                    foreach (var item in values)
                    {
                        var valuesByKey = new Dictionary<string, object>();
                        var dictionary = item as IDictionary;
                        var newRow = new XElement(row);

                        if (dictionary != null)
                        {
                            foreach (DictionaryEntry entry in dictionary)
                            {
                                valuesByKey[listLevelKeys[0] + "." + entry.Key] = entry.Value;
                            }
                        }
                        else
                        {
                            foreach (var property in item.GetType().GetProperties())
                            {
                                valuesByKey[listLevelKeys[0] + "." + property.Name] =
                                    property.GetValue(item);
                            }
                        }

                        ReplaceIfStatements(newRow, tags: valuesByKey);
                        ReplaceText(newRow, package, part, valuesByKey);

                        if (table.Descendants(WordNamespace + "tr").Contains(row))
                        {
                            row.AddBeforeSelf(newRow);
                        }
                        else
                        {
                            table.Add(newRow);
                        }
                    }

                    row.Remove();
                }
                else
                {
                    var matchTextProperty = new Regex(@"(?<={{).*?\.?.*?(?=}})")
                        .Match(innerText);

                    if (matchTextProperty.Success)
                    {
                        ReplaceText(row, package, part, tags);
                    }
                }
            }
        }

        private static object GetObjVal(object source, string propertyNames)
        {
            return GetObjVal(source, propertyNames.Split('.'));
        }

        private static object GetObjVal(object source, string[] propertyNames)
        {
            if (source == null)
            {
                return null;
            }

            var remaining = propertyNames.Skip(1).ToArray();
            var dictionary = source as IDictionary;

            if (dictionary != null)
            {
                if (!dictionary.Contains(propertyNames[0]))
                {
                    return null;
                }

                var value = dictionary[propertyNames[0]];
                return propertyNames.Length > 1
                    ? GetObjVal(value, remaining)
                    : value;
            }

            var property = source.GetType().GetProperty(propertyNames[0]);
            if (property == null)
            {
                return null;
            }

            var propertyValue = property.GetValue(source);
            return propertyNames.Length == 1
                ? propertyValue
                : GetObjVal(propertyValue, remaining);
        }

        private static void AvoidSplitTagText(XElement xmlElement)
        {
            foreach (var paragraph in xmlElement.Descendants(WordNamespace + "p"))
            {
                var texts = paragraph.Descendants(WordNamespace + "t").ToList();
                if (texts.Count < 2)
                {
                    continue;
                }

                var combined = string.Concat(texts.Select(x => x.Value));
                if (!Regex.IsMatch(combined, @"{{.*?}}"))
                {
                    continue;
                }

                var boundaries = new List<int> { 0 };
                foreach (var text in texts)
                {
                    boundaries.Add(boundaries[boundaries.Count - 1] + text.Value.Length);
                }

                var hasSplitTag = Regex.Matches(combined, @"{{.*?}}")
                    .Cast<Match>()
                    .Any(match =>
                    {
                        var start = boundaries.FindIndex(x => x > match.Index) - 1;
                        var end = boundaries.FindIndex(x => x >= match.Index + match.Length) - 1;
                        return start >= 0 && end >= 0 && start != end;
                    });

                if (!hasSplitTag)
                {
                    continue;
                }

                texts[0].Value = combined;
                foreach (var text in texts.Skip(1))
                {
                    text.Value = string.Empty;
                }
            }
        }

        private static bool EvaluateStatement(
            string tagValue,
            string comparisonOperator,
            string value)
        {
            var evaluated = EvaluateValue(tagValue);
            var result = false;

            if (evaluated is double)
            {
                double number;
                if (double.TryParse(value, out number))
                {
                    result = Compare((double)evaluated, number, comparisonOperator);
                }
            }
            else if (evaluated is int)
            {
                int number;
                if (int.TryParse(value, out number))
                {
                    result = Compare((int)evaluated, number, comparisonOperator);
                }
            }
            else if (evaluated is DateTime)
            {
                DateTime date;
                if (DateTime.TryParse(value, out date))
                {
                    result = Compare((DateTime)evaluated, date, comparisonOperator);
                }
            }
            else if (evaluated is string)
            {
                result = comparisonOperator == "=="
                    ? (string)evaluated == value
                    : comparisonOperator == "!=" && (string)evaluated != value;
            }
            else if (evaluated is bool)
            {
                bool boolean;
                if (bool.TryParse(value, out boolean))
                {
                    result = comparisonOperator == "=="
                        ? (bool)evaluated == boolean
                        : comparisonOperator == "!=" && (bool)evaluated != boolean;
                }
            }

            return result;
        }

        private static bool Compare<T>(
            T left,
            T right,
            string comparisonOperator)
            where T : IComparable<T>
        {
            var comparison = left.CompareTo(right);
            switch (comparisonOperator)
            {
                case "==": return comparison == 0;
                case "!=": return comparison != 0;
                case ">": return comparison > 0;
                case "<": return comparison < 0;
                case ">=": return comparison >= 0;
                case "<=": return comparison <= 0;
                default: return false;
            }
        }

        private static object EvaluateValue(string value)
        {
            double number;
            if (double.TryParse(value, out number))
            {
                return number;
            }

            int integer;
            if (int.TryParse(value, out integer))
            {
                return integer;
            }

            DateTime date;
            if (DateTime.TryParse(value, out date))
            {
                return date;
            }

            bool boolean;
            if (bool.TryParse(value, out boolean))
            {
                return boolean;
            }

            return value;
        }

        private static void ReplaceText(
            XElement xmlElement,
            MiniWordPackage package,
            MiniWordPart part,
            Dictionary<string, object> tags)
        {
            foreach (var paragraph in xmlElement
                         .Descendants(WordNamespace + "p")
                         .ToArray())
            {
                ReplaceTextParagraph(paragraph, package, part, tags);
            }
        }

        private static void ReplaceTextParagraph(
            XElement paragraph,
            MiniWordPackage package,
            MiniWordPart part,
            Dictionary<string, object> tags)
        {
            var runs = paragraph.Descendants(WordNamespace + "r").ToArray();
            foreach (var run in runs)
            {
                var texts = run.Descendants(WordNamespace + "t").ToArray();
                foreach (var text in texts)
                {
                    foreach (var tag in tags)
                    {
                        var fullMatch = text.Value.Contains("{{" + tag.Key + "}}");
                        var partialMatch = new Regex(
                            ".*{{(" + Regex.Escape(tag.Key) + "(\\.\\w+)+)}}.*")
                            .Match(text.Value);

                        if (!fullMatch &&
                            tag.Value is List<MiniWordForeach> foreachTags &&
                            foreachTags.Any(x => x.Value.Keys.Any(key =>
                                text.Value.Contains("{{" + tag.Key + "." + key + "}}"))))
                        {
                            fullMatch = true;
                        }

                        if (!fullMatch && !partialMatch.Success)
                        {
                            continue;
                        }

                        ReplaceValue(
                            run,
                            text,
                            fullMatch ? tag.Key : partialMatch.Groups[1].Value,
                            fullMatch ? tag.Value : GetObjVal(tags, partialMatch.Groups[1].Value),
                            package,
                            part);
                    }

                    if (text.Parent != null)
                    {
                        text.Value = EvaluateIfStatement(text.Value);
                        AddLineBreaks(run, text);
                    }
                }
            }
        }

        private static void ReplaceValue(
            XElement run,
            XElement text,
            string key,
            object value,
            MiniWordPackage package,
            MiniWordPart part)
        {
            var placeholder = "{{" + key + "}}";
            var strings = value as IEnumerable<string>;

            if (strings != null && !(value is string))
            {
                var first = true;
                foreach (var item in strings)
                {
                    if (!first)
                    {
                        run.Add(new XElement(WordNamespace + "br"));
                    }

                    var clone = new XElement(text);
                    clone.Value = EvaluateIfStatement(
                        text.Value.Replace(placeholder, item));
                    run.Add(clone);
                    first = false;
                }

                text.Remove();
            }
            else if (value is List<MiniWordForeach> foreachValues)
            {
                var generated = new XElement(WordNamespace + "t");
                text.Value = text.Value
                    .Replace("{{foreach", "")
                    .Replace("endforeach}}", "");

                var generatedItems = new List<Tuple<string, string>>();
                foreach (var item in foreachValues)
                {
                    var itemText = text.Value;
                    foreach (var entry in item.Value)
                    {
                        itemText = itemText.Replace(
                            "{{" + key + "." + entry.Key + "}}",
                            entry.Value?.ToString());
                    }

                    itemText = EvaluateIfStatement(itemText);
                    if (!string.IsNullOrEmpty(itemText))
                    {
                        generatedItems.Add(Tuple.Create(itemText, item.Separator));
                    }
                }

                generated.Value = string.Concat(generatedItems.Select((item, index) =>
                    index == generatedItems.Count - 1
                        ? item.Item1
                        : item.Item1 + item.Item2));
                run.Add(generated);
                text.Remove();
            }
            else if (IsHyperLink(value))
            {
                AddHyperLink(package, part, run, value);
                text.Remove();
            }
            else if (value is MiniWordColorText)
            {
                AddColorText(run, new[] { (MiniWordColorText)value });
                text.Remove();
            }
            else if (value is MiniWordColorText[])
            {
                AddColorText(run, (MiniWordColorText[])value);
                text.Remove();
            }
            else if (value is IEnumerable<MiniWordPicture>)
            {
                foreach (var picture in (IEnumerable<MiniWordPicture>)value)
                {
                    AddPicture(package, part, run, picture);
                }

                run.Add(new XElement(WordNamespace + "t", " "));
                text.Remove();
            }
            else if (value is MiniWordPicture)
            {
                AddPicture(package, part, run, (MiniWordPicture)value);
                text.Remove();
            }
            else
            {
                var formatted = value is DateTime
                    ? ((DateTime)value).ToString("yyyy-MM-dd HH:mm:ss")
                    : value?.ToString();
                text.Value = text.Value.Replace(placeholder, formatted ?? string.Empty);
            }
        }

        private static void AddLineBreaks(XElement run, XElement text)
        {
            var parts = Regex.Split(text.Value, "(<[a-zA-Z/].*?>|\n|\r\n)")
                .Where(x => x != "\n" && x != "\r\n")
                .ToArray();

            if (parts.Length <= 1)
            {
                return;
            }

            var first = true;
            foreach (var value in parts)
            {
                if (!first)
                {
                    run.Add(new XElement(WordNamespace + "br"));
                }

                var clone = new XElement(text);
                clone.Value = value;
                run.Add(clone);
                first = false;
            }

            text.Remove();
        }

        private static void ReplaceForeachStatements(
            XElement xmlElement,
            MiniWordPackage package,
            MiniWordPart part,
            Dictionary<string, object> data)
        {
            const string beginKey = "@foreach";
            const string endKey = "@endforeach";
            var between = GetBetweenElements(xmlElement, beginKey, endKey, false);

            while (between != null && between.Count > 0)
            {
                var begin = xmlElement.Descendants(WordNamespace + "p")
                    .FirstOrDefault(x => GetInnerText(x).Contains(beginKey));
                var end = xmlElement.Descendants(WordNamespace + "p")
                    .FirstOrDefault(x => GetInnerText(x).Contains(endKey));
                var match = Regex.Match(
                    GetInnerText(begin),
                    @".*{{(\w+(\.\w+)*)}}.*");

                if (!match.Success)
                {
                    throw new Exception("No matching data was found for the @foreach loop.");
                }

                var key = match.Groups[1].Value;
                begin.Remove();
                end.Remove();

                var insertionPoint = between.LastOrDefault();
                var templates = between.Select(x => new XElement(x)).ToList();
                var source = GetObjVal(data, key) as IList;

                if (source != null && source.Count > 0)
                {
                    var current = between;
                    for (var index = 0; index < source.Count; index++)
                    {
                        var values = source[index].ToDictionary();
                        foreach (var element in current)
                        {
                            if (element.Name == WordNamespace + "tbl")
                            {
                                GenerateTable(element, package, part, values);
                            }
                            else if (element.Name == WordNamespace + "p")
                            {
                                ReplaceTextParagraph(element, package, part, values);
                            }
                        }

                        ReplaceIfStatements(xmlElement, current, values);

                        if (index < source.Count - 1)
                        {
                            current = new List<XElement>();
                            foreach (var template in templates)
                            {
                                var copy = new XElement(template);
                                insertionPoint.AddAfterSelf(copy);
                                insertionPoint = copy;
                                current.Add(copy);
                            }
                        }
                    }
                }
                else
                {
                    foreach (var element in between)
                    {
                        element.Remove();
                    }
                }

                between = GetBetweenElements(xmlElement, beginKey, endKey, false);
            }
        }

        private static List<XElement> GetBetweenElements(
            XElement source,
            string beginKey,
            string endKey,
            bool copy)
        {
            var begin = source.Descendants(WordNamespace + "p")
                .FirstOrDefault(x => GetInnerText(x).Contains(beginKey));
            var beginIndex = source.Elements().ToList().IndexOf(begin);

            if (beginIndex < 0)
            {
                return null;
            }

            var result = new List<XElement>();
            foreach (var element in source.Elements().Skip(beginIndex + 1))
            {
                result.Add(copy ? new XElement(element) : element);
                if (element.Name == WordNamespace + "p" &&
                    GetInnerText(element).Contains(endKey))
                {
                    result.RemoveAt(result.Count - 1);
                    return result;
                }
            }

            return result;
        }

        private static void ReplaceIfStatements(
            XElement root,
            List<XElement> elements,
            Dictionary<string, object> tags)
        {
            var paragraphs = elements
                .Where(x => x.Name == WordNamespace + "p")
                .ToList();

            while (paragraphs.Any(x => GetInnerText(x).Contains("@if")))
            {
                var begin = paragraphs.First(x => GetInnerText(x).Contains("@if"));
                var end = paragraphs.First(x => GetInnerText(x).Contains("@endif"));
                var statement = GetInnerText(begin).Split(' ');
                var firstValue = GetObjVal(tags, statement[1]) ?? "NULL";
                var secondValue = GetObjVal(tags, statement[3]) ?? statement[3];
                var result = statement.Length == 4
                    ? EvaluateStatement(
                        firstValue.ToString(),
                        statement[2],
                        secondValue.ToString())
                    : !bool.Parse(firstValue.ToString());

                if (!result)
                {
                    var beginIndex = elements.IndexOf(begin);
                    var endIndex = elements.IndexOf(end);
                    for (var index = beginIndex + 1; index < endIndex; index++)
                    {
                        elements[index].Remove();
                    }
                }

                paragraphs.Remove(begin);
                paragraphs.Remove(end);
                begin.Remove();
                end.Remove();
            }
        }

        private static void ReplaceIfStatements(
            XElement xmlElement,
            Dictionary<string, object> tags)
        {
            ReplaceIfStatements(xmlElement, xmlElement.Descendants().ToList(), tags);
        }

        private static string EvaluateIfStatement(string text)
        {
            const string start = "{{if(";
            const string end = ")if";
            const string close = "endif}}";

            while (text.Contains(start))
            {
                var startIndex = text.IndexOf(start, StringComparison.Ordinal);
                var expressionEnd = text.IndexOf(end, startIndex, StringComparison.Ordinal);
                var statement = text.Substring(
                        startIndex + start.Length,
                        expressionEnd - startIndex - start.Length)
                    .Split(',');
                var result = EvaluateStatement(statement[0], statement[1], statement[2]);

                if (result)
                {
                    text = text.Remove(
                        startIndex,
                        expressionEnd - startIndex + end.Length);
                    var closeIndex = text.IndexOf(close, StringComparison.Ordinal);
                    text = text.Remove(closeIndex, close.Length);
                }
                else
                {
                    var closeIndex = text.IndexOf(close, StringComparison.Ordinal);
                    text = text.Remove(
                        startIndex,
                        closeIndex - startIndex + close.Length);
                }
            }

            return text;
        }

        private static bool IsHyperLink(object value)
        {
            return value is MiniWordHyperLink ||
                   value is IEnumerable<MiniWordHyperLink>;
        }

        private static void AddHyperLink(
            MiniWordPackage package,
            MiniWordPart part,
            XElement run,
            object value)
        {
            var links = value as IEnumerable<MiniWordHyperLink>;
            var hyperlinkValues = links == null
                ? new[] { (MiniWordHyperLink)value }
                : links.ToArray();
            var insertionPoint = run;

            foreach (var link in hyperlinkValues)
            {
                var relationshipId = package.AddHyperlink(part, link.Url);
                var hyperlink = new XElement(
                    WordNamespace + "hyperlink",
                    new XAttribute(WordNamespace + "tgtFrame", link.GetTargetFrame()),
                    new XAttribute(RelationshipNamespace + "id", relationshipId),
                    new XAttribute(WordNamespace + "docLocation", link.Url),
                    new XElement(
                        WordNamespace + "r",
                        new XElement(
                            WordNamespace + "rPr",
                            new XElement(
                                WordNamespace + "rStyle",
                                new XAttribute(WordNamespace + "val", "Hyperlink")),
                            new XElement(
                                WordNamespace + "color",
                                new XAttribute(
                                    WordNamespace + "val",
                                    "0000ff"),
                                new XAttribute(
                                    WordNamespace + "themeColor",
                                    "hyperlink")),
                            new XElement(
                                WordNamespace + "u",
                                new XAttribute(
                                    WordNamespace + "val",
                                    GetUnderlineValue(link.UnderLineValue)))),
                        new XElement(WordNamespace + "t", link.Text)));

                insertionPoint.AddAfterSelf(hyperlink);
                insertionPoint = hyperlink;
            }
        }

        private static void AddColorText(
            XElement run,
            MiniWordColorText[] values)
        {
            var insertionPoint = run;
            foreach (var value in values)
            {
                var properties = new XElement(WordNamespace + "rPr");
                if (!string.IsNullOrEmpty(value.FontColor))
                {
                    properties.Add(new XElement(
                        WordNamespace + "color",
                        new XAttribute(
                            WordNamespace + "val",
                            value.FontColor.Replace("#", ""))));
                }

                if (!string.IsNullOrEmpty(value.HighlightColor))
                {
                    properties.Add(new XElement(
                        WordNamespace + "shd",
                        new XAttribute(
                            WordNamespace + "val",
                            "clear"),
                        new XAttribute(
                            WordNamespace + "fill",
                            value.HighlightColor.Replace("#", ""))));
                }

                var newRun = new XElement(
                    WordNamespace + "r",
                    properties,
                    new XElement(WordNamespace + "t", value.Text));
                insertionPoint.AddAfterSelf(newRun);
                insertionPoint = newRun;
            }
        }

        private static void AddPicture(
            MiniWordPackage package,
            MiniWordPart part,
            XElement run,
            MiniWordPicture picture)
        {
            var data = picture.Bytes;
            if (picture.Path != null)
            {
                data = File.ReadAllBytes(picture.Path);
            }

            if (data == null)
            {
                throw new InvalidDataException("The picture does not contain any data");
            }

            var relationshipId = package.AddImage(part, picture, data);
            if (picture.WrappingType == MiniWordPictureWrappingType.Anchor)
            {
                AddPictureAnchor(package, part, run, relationshipId, picture);
            }
            else
            {
                AddPictureInline(package, part, run, relationshipId, picture);
            }
        }

        private static void AddPictureInline(
            MiniWordPackage package,
            MiniWordPart part,
            XElement run,
            string relationshipId,
            MiniWordPicture picture)
        {
            run.Add(new XElement(
                WordNamespace + "drawing",
                new XElement(
                    DrawingNamespace + "inline",
                    new XAttribute("distT", "0"),
                    new XAttribute("distB", "0"),
                    new XAttribute("distL", "0"),
                    new XAttribute("distR", "0"),
                    new XElement(
                        DrawingNamespace + "extent",
                        new XAttribute("cx", picture.Cx),
                        new XAttribute("cy", picture.Cy)),
                    new XElement(
                        DrawingNamespace + "effectExtent",
                        new XAttribute("l", "0"),
                        new XAttribute("t", "0"),
                        new XAttribute("r", "0"),
                        new XAttribute("b", "0")),
                    CreateDrawingProperties(package, part, picture),
                    new XElement(
                        DrawingNamespace + "cNvGraphicFramePr",
                        new XElement(
                            DrawingMainNamespace + "graphicFrameLocks",
                            new XAttribute("noChangeAspect", "1"))),
                    CreateGraphic(relationshipId, picture))));
        }

        private static void AddPictureAnchor(
            MiniWordPackage package,
            MiniWordPart part,
            XElement run,
            string relationshipId,
            MiniWordPicture picture)
        {
            run.Add(new XElement(
                WordNamespace + "drawing",
                new XElement(
                    DrawingNamespace + "anchor",
                    new XAttribute("distT", "0"),
                    new XAttribute("distB", "0"),
                    new XAttribute("distL", "114300"),
                    new XAttribute("distR", "114300"),
                    new XAttribute("simplePos", "0"),
                    new XAttribute("relativeHeight", "0"),
                    new XAttribute("behindDoc", picture.BehindDoc ? "1" : "0"),
                    new XAttribute("locked", "0"),
                    new XAttribute("layoutInCell", "1"),
                    new XAttribute("allowOverlap", picture.AllowOverlap ? "1" : "0"),
                    new XElement(
                        DrawingNamespace + "simplePos",
                        new XAttribute("x", "0"),
                        new XAttribute("y", "0")),
                    new XElement(
                        DrawingNamespace + "positionH",
                        new XAttribute("relativeFrom", "column"),
                        new XElement(
                            DrawingNamespace + "posOffset",
                            picture.HorizontalPositionOffset * 9525)),
                    new XElement(
                        DrawingNamespace + "positionV",
                        new XAttribute("relativeFrom", "paragraph"),
                        new XElement(
                            DrawingNamespace + "posOffset",
                            picture.VerticalPositionOffset * 9525)),
                    new XElement(
                        DrawingNamespace + "extent",
                        new XAttribute("cx", picture.Cx),
                        new XAttribute("cy", picture.Cy)),
                    new XElement(
                        DrawingNamespace + "effectExtent",
                        new XAttribute("l", "0"),
                        new XAttribute("t", "0"),
                        new XAttribute("r", "0"),
                        new XAttribute("b", "0")),
                    new XElement(DrawingNamespace + "wrapNone"),
                    CreateDrawingProperties(package, part, picture),
                    new XElement(DrawingNamespace + "cNvGraphicFramePr"),
                    CreateGraphic(relationshipId, picture))));
        }

        private static XElement CreateDrawingProperties(
            MiniWordPackage package,
            MiniWordPart part,
            MiniWordPicture picture)
        {
            return new XElement(
                DrawingNamespace + "docPr",
                new XAttribute("id", package.GetNextDrawingId(part)),
                new XAttribute("name", "Picture " + Guid.NewGuid().ToString("N")));
        }

        private static XElement CreateGraphic(
            string relationshipId,
            MiniWordPicture picture)
        {
            return new XElement(
                DrawingMainNamespace + "graphic",
                new XElement(
                    DrawingMainNamespace + "graphicData",
                    new XAttribute(
                        "uri",
                        "http://schemas.openxmlformats.org/drawingml/2006/picture"),
                    new XElement(
                        PictureNamespace + "pic",
                        new XElement(
                            PictureNamespace + "nvPicPr",
                            new XElement(
                                PictureNamespace + "cNvPr",
                                new XAttribute("id", "0"),
                                new XAttribute(
                                    "name",
                                    "Image " + Guid.NewGuid().ToString("N") + "." +
                                    picture.Extension)),
                            new XElement(PictureNamespace + "cNvPicPr")),
                        new XElement(
                            PictureNamespace + "blipFill",
                            new XElement(
                                DrawingMainNamespace + "blip",
                                new XAttribute(
                                    RelationshipNamespace + "embed",
                                    relationshipId),
                                new XAttribute("cstate", "print")),
                            new XElement(
                                DrawingMainNamespace + "stretch",
                                new XElement(DrawingMainNamespace + "fillRect"))),
                        new XElement(
                            PictureNamespace + "spPr",
                            new XElement(
                                DrawingMainNamespace + "xfrm",
                                new XElement(
                                    DrawingMainNamespace + "off",
                                    new XAttribute("x", "0"),
                                    new XAttribute("y", "0")),
                                new XElement(
                                    DrawingMainNamespace + "ext",
                                    new XAttribute("cx", picture.Cx),
                                    new XAttribute("cy", picture.Cy))),
                            new XElement(
                                DrawingMainNamespace + "prstGeom",
                                new XAttribute("prst", "rect"),
                                new XElement(DrawingMainNamespace + "avLst"))))));
        }

        private static string GetInnerText(XElement element)
        {
            return string.Concat(element.DescendantsAndSelf(WordNamespace + "t")
                .Select(x => x.Value));
        }

        private static string GetUnderlineValue(UnderlineValues value)
        {
            switch (value)
            {
                case UnderlineValues.Words: return "words";
                case UnderlineValues.Double: return "double";
                case UnderlineValues.Thick: return "thick";
                case UnderlineValues.Dotted: return "dotted";
                case UnderlineValues.DottedHeavy: return "dottedHeavy";
                case UnderlineValues.Dash: return "dash";
                case UnderlineValues.DashedHeavy: return "dashedHeavy";
                case UnderlineValues.DashLong: return "dashLong";
                case UnderlineValues.DashLongHeavy: return "dashLongHeavy";
                case UnderlineValues.DotDash: return "dotDash";
                case UnderlineValues.DashDotHeavy: return "dashDotHeavy";
                case UnderlineValues.DotDotDash: return "dotDotDash";
                case UnderlineValues.DashDotDotHeavy: return "dashDotDotHeavy";
                case UnderlineValues.Wave: return "wave";
                case UnderlineValues.WavyHeavy: return "wavyHeavy";
                case UnderlineValues.WavyDouble: return "wavyDouble";
                case UnderlineValues.None: return "none";
                default: return "single";
            }
        }

        private static byte[] GetBytes(string path)
        {
            return GetByteAsync(path).GetAwaiter().GetResult();
        }

        private static async Task<byte[]> GetByteAsync(
            string path,
            CancellationToken token = default(CancellationToken))
        {
            using (var stream = new FileStream(
                path,
                FileMode.Open,
                FileAccess.Read,
                FileShare.ReadWrite,
                4096,
                true))
            using (var output = new MemoryStream())
            {
                await stream.CopyToAsync(output, 81920, token).ConfigureAwait(false);
                return output.ToArray();
            }
        }
    }
}
