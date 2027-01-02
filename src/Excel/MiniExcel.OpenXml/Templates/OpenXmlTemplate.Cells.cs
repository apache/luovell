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
    // Compile decoded text once, separately for each rich-text run. No substituted value is
    // ever scanned for more placeholders or directives.
    private sealed class TemplateText
    {
        private readonly struct Part(string text, bool isKey = false, ConditionalBlock? condition = null)
        {
            public string Text { get; } = text;
            public bool IsKey { get; } = isKey;
            public ConditionalBlock? Condition { get; } = condition;
        }
        private readonly Part[] _parts;
        private readonly string?[]? _fragments;
        private string? _joined;

        public string? WholeKey => _parts is [{ IsKey: true } key] ? key.Text : null;
        public bool HasLiteral { get; }
        public bool IsEmpty => _parts is [{ Text.Length: 0, IsKey: false }];
        public bool HasCondition { get; }
        public bool IncompleteCondition { get; }
        private readonly bool _formula;
        public string[] Keys { get; } = [];

        private IEnumerable<string> EnumerateKeys()
        {
            foreach (var part in _parts)
            {
                if (part.IsKey)
                    yield return part.Text;
                if (part.Condition is not null)
                {
                    foreach (var key in part.Condition.Original.Keys)
                        yield return key;
                }
            }
        }

        public TemplateText(string source, bool parseConditions = true)
        {
            _formula = source.StartsWith("$=", StringComparison.Ordinal);
            if (!source.Contains("{{") && (!parseConditions || !source.Contains("@if(")))
            {
                IncompleteCondition = parseConditions && HasClosingDirective(source);
                _parts = [new Part(source)];
                HasLiteral = source.Length > 0;
                return;
            }

            var parts = new List<Part>();
            var offset = 0;
            while (parseConditions)
            {
                var start = source.IndexOf("@if(", offset, StringComparison.Ordinal);
                if (start < 0)
                    break;
                var end = source.IndexOf("@endif", start, StringComparison.Ordinal);
                if (end < 0)
                {
                    IncompleteCondition = true;
                    break;
                }

                AddText(start);
                var block = source.Substring(start, end + 6 - start);
                parts.Add(new Part(block, condition: new ConditionalBlock(block)));
                offset = end + 6;
            }
            AddText(source.Length);
            _parts = parts.ToArray();
            Keys = EnumerateKeys().Distinct().ToArray();
            HasLiteral = _parts.Any(p => !p.IsKey && p.Condition is null && p.Text.Length > 0);
            HasCondition = _parts.Any(p => p.Condition is not null);
            IncompleteCondition |= parseConditions && _parts.Any(p => p.Condition is null && !p.IsKey && HasClosingDirective(p.Text));
            if (_parts.Length > 1)
                _fragments = new string?[_parts.Length];

            void AddText(int end)
            {
                if (end == offset)
                    return;
                var text = source.Substring(offset, end - offset);
                var start = 0;
                foreach (Match match in TemplateRegex.Matches(text))
                {
                    if (start != match.Index)
                        parts.Add(new Part(text.Substring(start, match.Index - start)));
                    parts.Add(new Part(match.Groups[1].Value, isKey: true));
                    start = match.Index + match.Length;
                }
                if (start < text.Length)
                    parts.Add(new Part(text.Substring(start)));
            }
        }

        private static bool HasClosingDirective(string text)
        {
            if (!text.Contains("@end") && !text.Contains("@else"))
                return false;
            return SplitIfBlock(text).Any(line => line is "@endif" or "@else" || line.StartsWith("@elseif(", StringComparison.Ordinal));
        }

        // Null is reserved for output made entirely of resolved null placeholders. A literal,
        // a missing collection member or an explicit empty string produces text instead.
        public string? Render(XRowInfo row, Dictionary<string, string?>? scalars) => Render(row, scalars, out _);

        public string? Render(XRowInfo row, Dictionary<string, string?>? scalars, out bool formula)
        {
            // A formula is a property of the template (or the selected branch), never of the data.
            formula = _formula;
            if (_fragments is null)
            {
                if (_parts[0].Condition is { } block)
                    return block.Select(row, scalars).Render(row, scalars, out formula);
                return RenderPart(_parts[0]);
            }

            // Repeated cells often resolve to the same strings. Reuse the joined text only
            // after resolving every part, including each cell's scalars and conditional branches.
            var hasValue = false;
            var changed = false;
            for (var i = 0; i < _parts.Length; i++)
            {
                var value = RenderPart(_parts[i]);
                changed |= !ReferenceEquals(_fragments[i], value);
                _fragments[i] = value;
                hasValue |= value is not null;
            }
            if (changed)
                _joined = hasValue ? string.Concat(_fragments) : null;
            return _joined;

            string? RenderPart(Part part)
            {
                if (part.Condition is not null)
                    return part.Condition.Select(row, scalars).Render(row, scalars);
                if (!part.IsKey)
                    return part.Text;
                return scalars is not null && scalars.TryGetValue(part.Text, out var value) ? value : row.Resolve(part.Text);
            }
        }
    }

    private sealed class ConditionalBlock
    {
        private readonly List<(string Member, string Operator, TemplateText Operand, TemplateText Body)> _branches = [];
        private static readonly TemplateText Empty = new("", false);
        private readonly TemplateText? _otherwise;
        public TemplateText Original { get; }

        public ConditionalBlock(string source)
        {
            Original = new TemplateText(source, parseConditions: false);
            var lines = SplitIfBlock(source);
            for (var i = 0; i + 1 < lines.Length; i++)
            {
                // Ignore padding on the directive itself. Keep the branch body verbatim.
                var line = lines[i].Trim();
                if (line == "@else")
                {
                    _otherwise = new TemplateText(lines[i + 1], parseConditions: false);
                    break;
                }
                if (!line.EndsWith(")", StringComparison.Ordinal) ||
                    !(line.StartsWith("@if(", StringComparison.Ordinal) || line.StartsWith("@elseif(", StringComparison.Ordinal)))
                    continue;

                var condition = line[(line.IndexOf('(') + 1)..^1].Split([' '], 3, StringSplitOptions.RemoveEmptyEntries);
                if (condition.Length == 3)
                {
                    _branches.Add((condition[0], condition[1], new TemplateText(condition[2], false),
                        new TemplateText(lines[++i], false)));
                }
            }
        }

        public TemplateText Select(XRowInfo row, Dictionary<string, string?>? scalars)
        {
            if (row.Primary is null)
                return Original;

            foreach (var branch in _branches)
            {
                var operand = branch.Operand.Render(row, scalars) ?? "";
                if (EvaluateStatement(row.Primary.ReadMember(branch.Member), branch.Operator, operand))
                    return branch.Body;
            }

            return _otherwise ?? Empty;
        }
    }

    private sealed class TemplateCell
    {
        private static readonly XName InlineStringName = SpreadsheetNs + "is";
        private static readonly XName ValueName = SpreadsheetNs + "v";
        private readonly XElement _cell;
        private readonly XAttribute _reference;
        private readonly string _column;
        private readonly XElement? _content;
        private XElement? _displayed;
        private XElement? _extensions;
        private XElement? _formula;
        private readonly bool _hasCachedFormula;
        private readonly (XText Target, TemplateText Text)[] _runs;
        private readonly bool _preserveContent;
        private XElement? _typedValue;
        private XAttribute? _removedType;
        private readonly XNode? _nodeAfterContent;
        private Dictionary<string, string?>? _scalars;

        public Dictionary<string, string?> Scalars => _scalars ??= [];
        public string[] Keys { get; }
        public string? WholeKey => _runs.Length == 1 ? _runs[0].Text.WholeKey : null;
        public string? ControlText => _runs.Length == 1 && !_hasCachedFormula ? _runs[0].Target.Value : null;
        public bool PlaceholdersOnly => !_runs.Any(run => run.Text.HasLiteral);
        public bool HasCondition => _runs.Any(run => run.Text.HasCondition);
        public bool Repeat { get; set; }
        public bool HasImage => _content?.Parent is not null && _content.Value.Contains(ImageMarkerPrefix);

        public TemplateCell(XElement cell, Dictionary<string, TemplateText> textCache)
        {
            _cell = cell;
            _reference = cell.Attribute("r")!;
            _column = StringHelper.GetLetters(_reference.Value);
            _content = cell.Element(ValueName) ?? cell.Element(InlineStringName);
            if (_content is null)
            {
                Keys = [];
                _runs = [];
                return;
            }

            _displayed = _content;
            _nodeAfterContent = _content.NextNode;
            _hasCachedFormula = cell.Element(SpreadsheetNs + "f") is not null;
            _runs = GetTextElements(_content).SelectMany(t => t.Nodes().OfType<XText>())
                .Select(target => (target, Parse(target.Value))).ToArray();
            // An incomplete control block is literal. Binding individual runs here would
            // disclose both branches of a condition that spans rich-text runs.
            if (_runs.Any(run => run.Text.IncompleteCondition))
            {
                _runs = [];
                Keys = [];
                return;
            }

            Keys = _runs.Length == 1 ? _runs[0].Text.Keys : _runs.SelectMany(run => run.Text.Keys).Distinct().ToArray();
            Repeat = HasCondition || Keys.Any(key => key.StartsWith("$", StringComparison.Ordinal));
            _preserveContent = HasMetadata(_content);

            // Cells on a worksheet render sequentially. Reuse the parsed expression, keeping the
            // XML target and scalar bindings local to each cell.
            TemplateText Parse(string source)
            {
                if (source.StartsWith("@header{{", StringComparison.Ordinal) && SingleText(cell) is not null)
                    source = source[7..];
                if (!textCache.TryGetValue(source, out var text))
                {
                    text = new TemplateText(source);
                    if (text.Keys.Length != 0 || text.HasCondition)
                        textCache.Add(source, text);
                }
                return text;
            }
        }

        public static bool HasMetadata(XElement content) =>
            content.DescendantsAndSelf().Attributes().Any(a =>
                !a.IsNamespaceDeclaration && a.Name != XNamespace.Xml + "space" &&
                (a.Name.Namespace != XNamespace.None || a.Parent?.Name.LocalName is "is" or "v" or "t")) ||
            content.DescendantNodes().Any(n => n is XComment or XProcessingInstruction ||
                n is XElement element && element.Name.Namespace != SpreadsheetNs);

        // Phonetic annotations and extension elements are not part of the displayed text.
        public static IEnumerable<XElement> GetTextElements(XElement content)
        {
            if (content.Name == ValueName)
            {
                yield return content;
                yield break;
            }
            foreach (var child in content.Elements())
            {
                if (child.Name == SpreadsheetNs + "t")
                    yield return child;
                else if (child.Name == SpreadsheetNs + "r" && child.Element(SpreadsheetNs + "t") is { } text)
                    yield return text;
            }
        }

        // Control markers have to occupy one displayed text node. A formula, its cache,
        // and phonetic annotations must never be combined into a directive.
        public static string? SingleText(XElement cell)
        {
            var content = cell.Element(ValueName) ?? cell.Element(InlineStringName);
            if (content is null || cell.Element(SpreadsheetNs + "f") is not null)
                return null;

            string? value = null;
            foreach (var target in GetTextElements(content))
            {
                foreach (var text in target.Nodes().OfType<XText>())
                {
                    if (value is not null)
                        return null;
                    value = text.Value;
                }
            }
            return value;
        }

        public void SetType(Type? type)
        {
            if (_hasCachedFormula)
                return;

            if (type == typeof(bool) || TypeHelper.IsNumericType(type) && !type!.IsEnum)
            {
                _cell.SetAttributeValue("t", type == typeof(bool) ? ExcelDataTypes.Boolean : null);
                if (_content!.Name == InlineStringName)
                    _typedValue = new XElement(ValueName);
            }
        }

        public void Render(XRowInfo row, string index, bool first, List<string> formulaRefs)
        {
            _reference.Value = _column + index;
            if (_content is null || _runs.Length == 0)
            {
                if (_content is { FirstNode: null } && _content.Name == ValueName && !_preserveContent)
                    SetContent(null);
                return;
            }

            // A literal or scalar-only cell alongside a collection belongs to its first row (#771).
            var clear = !first && !Repeat;
            var allNull = Keys.Length != 0;
            var formula = false;
            string? value = null;
            foreach (var (target, text) in _runs)
            {
                // Scalar-only cells can still represent a real blank on subsequent rows.
                value = text.Render(row, _scalars, out formula);
                allNull &= value is null || text.IsEmpty;
                if (clear)
                    value = "";
                if (_typedValue is null)
                {
                    target.Value = value ?? "";
                    if (first && target.Parent?.Name == SpreadsheetNs + "t" && (Repeat || XmlHelper.HasLeadingOrTrailingWhiteSpace(value)))
                        target.Parent.SetAttributeValue(XNamespace.Xml + "space", "preserve");
                }
            }

            if (allNull)
            {
                // A cached <v> can be empty without changing the formula or its type.
                SetTypeVisible(_hasCachedFormula);
                if (!_preserveContent)
                    SetContent(null);
                else if (_content.Name == InlineStringName)
                    SetContent(CopyMetadata(_content, ValueName));
                return;
            }

            if (!clear && formula && _runs.Length == 1 && _content.Name == InlineStringName)
            {
                _formula ??= new XElement(SpreadsheetNs + "f");
                SetTypeVisible(false);
                SetContent(WithValue(_formula, value![2..]));
                formulaRefs.Add(_reference.Value);
                return;
            }

            SetTypeVisible(true);
            var emptyValue = (_typedValue is not null || _content.Name == ValueName) &&
                ((string?)_cell.Attribute("t") == ExcelDataTypes.CalculatedString
                    ? string.IsNullOrEmpty(value) : string.IsNullOrWhiteSpace(value));
            SetContent(emptyValue && !_preserveContent ? null :
                _typedValue is null ? _content : WithValue(_typedValue, value ?? ""));
        }

        private XElement WithValue(XElement target, string value)
        {
            if (_preserveContent)
            {
                var result = CopyMetadata(_content!, target.Name);
                result.AddFirst(value);
                return result;
            }
            target.Value = value;
            return target;
        }

        private void SetTypeVisible(bool visible)
        {
            if (!visible && _cell.Attribute("t") is { } type)
            {
                _removedType = type;
                type.Remove();
            }
            else if (visible && _removedType is not null)
            {
                _cell.Add(_removedType);
                _removedType = null;
            }
        }

        // Swap only the cell's content. Keep the original text runs for the next item and
        // keep the position of any following nodes (comments, extensions, etc.).
        private void SetContent(XElement? content)
        {
            if (_displayed == content)
                return;

            _displayed?.Remove();
            _extensions?.Remove();
            _extensions = null;
            _displayed = content;
            if (content is null)
                return;

            if (_nodeAfterContent is not null)
                _nodeAfterContent.AddBeforeSelf(content);
            else
                _cell.Add(content);

            // <v> and <f> are leaf elements. Keep the original <is> container for
            // extension children only. It has no <t> or <r> that can act as a second value.
            if (_preserveContent && content != _content && content.HasElements)
            {
                _extensions = new XElement(InlineStringName, content.Elements());
                content.Elements().Remove();
                CopyCompatibility(content, _extensions);
                content.AddAfterSelf(_extensions);
            }
        }
    }
}
