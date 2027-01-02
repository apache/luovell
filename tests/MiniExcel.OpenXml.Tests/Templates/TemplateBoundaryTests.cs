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

using System.Xml.Linq;
using Apache.Luovell.OpenXml.Tests.Utils;
using ClosedXML.Excel;

namespace Apache.Luovell.OpenXml.Tests.Templates;

public class TemplateBoundaryTests
{
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private readonly OpenXmlTemplater _templater = new();

    private static byte[] Template(string cells, string? shared = null, string sharedAttributes = "",
        string followingRows = "", string tail = "", string dimension = "A1:B1", string? worksheet = null)
    {
        using var stream = new MemoryStream();
        using (var book = new XLWorkbook())
        {
            book.AddWorksheet("Data").Cell("A1").Value = "seed";
            book.SaveAs(stream);
        }
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            Write("xl/worksheets/sheet1.xml", worksheet ?? $"""
                <worksheet xmlns="{Main}" xmlns:mc="{Mc}" xmlns:z="urn:sheet" mc:Ignorable="z">
                  <dimension ref="{dimension}"/><sheetData><row r="1">{cells}</row>{followingRows}</sheetData>
                  {tail}
                </worksheet>
                """);
            if (shared is not null)
                Write("xl/sharedStrings.xml", $"""<sst xmlns="{Main}" xmlns:mc="{Mc}" {sharedAttributes}><si>{shared}</si></sst>""");

            void Write(string name, string xml)
            {
                using var output = zip.GetEntry(name)!.Open();
                output.SetLength(0);
                using var writer = new StreamWriter(output);
                writer.Write(xml);
            }
        }
        return stream.ToArray();
    }

    private static string Inline(string content) => $"""<c t="inlineStr"><is>{content}</is></c>""";
    private const string Shared = """<c t="s"><v>0</v></c>""";

    private async Task<XElement> Fill(byte[] template, object data, bool useAsync = false, OpenXmlConfiguration? config = null)
    {
        using var output = new MemoryStream();
        if (useAsync)
            await _templater.FillTemplateAsync(output, template, data, configuration: config);
        else
            _templater.FillTemplate(output, template, data, configuration: config);
        return XElement.Parse(SheetMarkupAssert.ReadSheetXml(output));
    }

    [Theory]
    [InlineData(true, true)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(false, false)]
    public async Task SplitTokensRemainLiteralAndIntactNeighborExpands(bool shared, bool useAsync)
    {
        const string key = "<r><rPr><b/></rPr><t>{{items.</t></r><r><t>Name}}</t></r>";
        var template = Template((shared ? Shared : Inline(key)) + Inline("<t>{{items.Name}}</t>"), shared ? key : null);
        var sheet = await Fill(template, new { items = new[] { new { Name = "Joe" }, new { Name = "Ada" } } }, useAsync);
        var cells = sheet.Descendants(Main + "c").ToDictionary(c => (string)c.Attribute("r")!);
        Assert.Equal(["{{items.", "Name}}"], cells["A1"].Descendants(Main + "t").Select(t => t.Value));
        Assert.Single(cells["A1"].Descendants(Main + "b"));
        Assert.Equal("Joe", cells["B1"].Value);
        Assert.Equal("Ada", cells["B2"].Value);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task SplitConditionDoesNotBindEitherBranch(bool shared)
    {
        const string block = "<r><t>@if(Qty == 1)\n</t></r><r><t>{{items.Name}}</t></r>" +
            "<r><t>\n@else\n</t></r><r><t>{{items.Secret}}</t></r><r><t>\n@endif</t></r>";
        var template = Template(shared ? Shared : Inline(block), shared ? block : null);
        var sheet = await Fill(template, new { items = new[] { new { Qty = 1, Name = "Joe", Secret = "other" } } }, shared);
        Assert.Equal("@if(Qty == 1)\n{{items.Name}}\n@else\n{{items.Secret}}\n@endif", Assert.Single(sheet.Descendants(Main + "c")).Value);
    }

    [Fact]
    public async Task FormulaPrefixMustComeFromOneTemplateFragment()
    {
        var sheet = await Fill(Template(Inline("<t>{{x}}</t>") + Inline("<r><t>{{x}}</t></r>") +
            Inline("<t>{{items.Empty}}{{x}}</t>") + Inline("<r><t>$</t></r><r><t>=1+2</t></r>") +
            Inline("<t>$=1+{{$rowindex}}</t><rPh sb=\"0\" eb=\"1\"><t>+7</t></rPh>") +
            Inline("<t>{{items.<!--keep-->Empty}}</t>") + Inline("<t>Reply @header{{title}}</t>")),
            new { x = "$=1+2", items = new[] { new { Empty = "" } }, title = "a😀b" });
        Assert.Equal("1+1", Assert.Single(sheet.Descendants(Main + "f")).Value);
        var cells = sheet.Descendants(Main + "c").ToArray();
        Assert.All(cells.Take(4), c => Assert.Equal("$=1+2", c.Value));
        Assert.Equal("{{items.Empty}}", cells[5].Value);
        Assert.Equal("keep", Assert.Single(cells[5].DescendantNodes().OfType<XComment>()).Value);
        Assert.Equal("Reply @headera😀b", cells[6].Value);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task SharedFormulaAndGroupIgnorePhonetics(bool disk)
    {
        const string phonetic = """<rPh sb="0" eb="1"><t>+7</t></rPh>""";
        var config = new OpenXmlConfiguration { EnableSharedStringCache = disk, SharedStringCacheSize = 0 };
        var sheet = await Fill(Template(Shared, "<r><t>$=1+2</t></r>" + phonetic), new { }, disk, config);
        Assert.Equal("1+2", Assert.Single(sheet.Descendants(Main + "f")).Value);
        var group = Template(Shared, "<r><t>@group</t></r>" + phonetic, followingRows:
            """<row r="2"><c t="inlineStr"><is><t>{{items.Name}}</t></is></c></row><row r="3"><c t="inlineStr"><is><t>@endgroup</t></is></c></row>""");
        var grouped = await Fill(group, new { items = new[] { new { Name = "Joe" } } }, disk, config);
        Assert.Equal("Joe", Assert.Single(grouped.Descendants(Main + "c")).Value);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task TypedAndBlankValuesKeepCurrentRowMetadata(bool useAsync)
    {
        var template = Template(Inline("""<t z:tag="{{items.Name}}">{{items.Qty}}</t><!--{{items.Name}}--><?owner {{items.Name}}?><z:keep id="1"/>""") +
            Inline("""<t z:flag="y">{{items.Flag}}</t>""") + Inline("""<t z:tag="{{items.Name}}">{{items.Text}}</t>"""));
        var items = new[]
        {
            new { Name = "Joe", Qty = (int?)1, Flag = (bool?)true, Text = (string?)"one" },
            new { Name = "Ada", Qty = (int?)null, Flag = (bool?)null, Text = (string?)null },
            new { Name = "Bob", Qty = (int?)null, Flag = (bool?)null, Text = (string?)null },
            new { Name = "Eve", Qty = (int?)2, Flag = (bool?)false, Text = (string?)"two" }
        };
        using var output = new MemoryStream();
        if (useAsync)
            await _templater.FillTemplateAsync(output, template, new { items });
        else
            _templater.FillTemplate(output, template, new { items });
        var sheet = XElement.Parse(SheetMarkupAssert.ReadSheetXml(output));
        var names = items.Select(i => i.Name).ToArray();
        Assert.Equal(names, sheet.DescendantNodes().OfType<XComment>().Select(c => c.Value));
        Assert.Equal(names, sheet.DescendantNodes().OfType<XProcessingInstruction>().Select(pi => pi.Data));
        Assert.Equal(names.SelectMany(name => new[] { name, name }), sheet.Descendants().Attributes(XName.Get("tag", "urn:sheet")).Select(a => a.Value));
        var extensions = sheet.Descendants(XName.Get("keep", "urn:sheet")).ToArray();
        Assert.Equal(4, extensions.Length);
        Assert.All(extensions, e =>
        {
            Assert.Equal(Main + "is", e.Parent?.Name);
            Assert.Empty(e.Parent!.Elements(Main + "t"));
        });
        output.Position = 0;
        using var book = new XLWorkbook(output);
        var ws = book.Worksheet(1);
        ws.Cell("D1").FormulaA1 = "SUM(A1:A4)";
        Assert.Equal(3, ws.Cell("D1").GetDouble());
        Assert.True(ws.Cell("B1").GetBoolean());
        Assert.False(ws.Cell("B4").GetBoolean());
        Assert.Equal(XLDataType.Blank, ws.Cell("C2").DataType);
        ws.Cell("D2").FormulaA1 = "ISBLANK(A2)";
        Assert.True(ws.Cell("D2").GetBoolean());
    }

    [Fact]
    public async Task NamespaceBindingsFollowSharedMetadataToWorksheet()
    {
        var sheet = await Fill(Template(Shared, """<r><t mc:Ignorable="z" z:custom="1">text</t></r>""",
            """xmlns:z="urn:shared" """), new { });
        var text = Assert.Single(sheet.Descendants(Main + "t"));
        Assert.Equal("urn:shared", text.GetNamespaceOfPrefix((string)text.Attribute(Mc + "Ignorable")!)?.NamespaceName);
        var inherited = await Fill(Template(Shared, """<t z:custom="1">{{items.Qty}}</t>""",
            """xmlns:z="urn:shared" mc:Ignorable="z" mc:PreserveAttributes="z:custom" """), new { items = new[] { new { Qty = 1 } } });
        var value = Assert.Single(inherited.Descendants(Main + "v"));
        Assert.Equal("1", (string?)value.Attribute(XName.Get("custom", "urn:shared")));
        Assert.Equal("urn:shared", value.GetNamespaceOfPrefix((string)value.Attribute(Mc + "Ignorable")!)?.NamespaceName);
        Assert.Equal("z:custom", (string?)value.Attribute(Mc + "PreserveAttributes"));
    }

    [Fact]
    public async Task BlankRetainsBothShadowedNamespaces()
    {
        var template = Template("""<c t="inlineStr"><is xmlns:z="urn:outer" mc:Ignorable="z" z:a="1"><t xmlns:z="urn:inner" mc:Ignorable="z" z:a="2">{{x}}</t></is></c>""");
        var sheet = await Fill(template, new { x = (string?)null });
        var v = Assert.Single(sheet.Descendants(Main + "v"));
        var ignored = ((string)v.Attribute(Mc + "Ignorable")!).Split(' ').Select(p => v.GetNamespaceOfPrefix(p)?.NamespaceName);
        Assert.Equal(new[] { "urn:inner", "urn:outer" }, ignored.Order());
        Assert.Equal("1", (string?)v.Attribute(XName.Get("a", "urn:outer")));
        Assert.Equal("2", (string?)v.Attribute(XName.Get("a", "urn:inner")));
    }

    [Fact]
    public async Task LaterVerticalMergeControlsStrideAndNullScalarRemainsBlank()
    {
        var template = Template(Inline("<t>{{items.Name}}</t>") + Inline("<t>{{items.Qty}}</t>") + Inline("<t>{{title}}</t>"),
            followingRows: """<row r="3"><c r="A3"><v>10</v></c></row>""",
            tail: """<mergeCells count="1"><mergeCell ref="B1:B2"/></mergeCells>""", dimension: "A1:C3");
        var sheet = await Fill(template, new { items = new[] { new { Name = "Joe", Qty = 1 }, new { Name = "Ada", Qty = 2 } }, title = DBNull.Value });
        Assert.Equal(["B1:B2", "B3:B4"], sheet.Descendants(Main + "mergeCell").Select(m => (string?)m.Attribute("ref")));
        Assert.Equal("A1:C5", (string?)sheet.Element(Main + "dimension")?.Attribute("ref"));
        var cells = sheet.Descendants(Main + "c").ToDictionary(c => (string)c.Attribute("r")!);
        Assert.Equal("Ada", cells["A3"].Value);
        Assert.Equal("10", cells["A5"].Value);
        Assert.Empty(cells["C1"].Elements());
        Assert.Empty(cells["C3"].Elements());
    }

    [Fact]
    public async Task OnlySelectedConditionalBranchesResolveParameters()
    {
        var template = Template(Inline("<t>@if(Qty == 1)\n{{items.Name}}\n@else\n{{missing}}\n@endif</t>"));
        var config = new OpenXmlConfiguration { IgnoreTemplateParameterMissing = false };
        var sheet = await Fill(template, new { items = new[] { new { Qty = 1, Name = "Joe" } } }, config: config);
        Assert.Equal("Joe", Assert.Single(sheet.Descendants(Main + "c")).Value);
        await Assert.ThrowsAsync<KeyNotFoundException>(() => Fill(template, new { items = new[] { new { Qty = 2, Name = "Ada" } } }, true, config));
        var sparse = new[] { new Dictionary<string, object?> { ["Name"] = "Ada" } };
        var noElse = Template(Inline("<t>@if(Qty == 1)\n{{items.Name}}\n@endif</t>"));
        var empty = await Fill(noElse, new { items = sparse });
        Assert.Empty(Assert.Single(empty.Descendants(Main + "c")).Value);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ShortSharedStringIsNotPaddedByTheDiskCache(bool useAsync)
    {
        var config = new OpenXmlConfiguration { EnableSharedStringCache = true, SharedStringCacheSize = 0 };
        var sheet = await Fill(Template(Shared, "<t>plain</t>"), new { }, useAsync, config);
        Assert.Equal("plain", Assert.Single(sheet.Descendants(Main + "t")).Value);
    }

    [Fact]
    public async Task CancellingDuringBindingStopsAndDisposesTheEnumerator()
    {
        using var source = new CancellationTokenSource();
        var template = Template(Inline("<t>{{items.Name}}</t>"));
        using var output = new MemoryStream();
        var count = 0;
        var disposed = false;
        IEnumerable<object> Values()
        {
            try
            {
                for (var i = 0; i < 10; i++)
                {
                    count++;
                    source.Cancel();
                    yield return new { Name = "Joe" };
                }
            }
            finally
            {
                disposed = true;
            }
        }

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            _templater.FillTemplateAsync(output, template, new { items = Values() }, cancellationToken: source.Token));
        Assert.Equal(1, count);
        Assert.True(disposed);
        Assert.True(output.CanWrite);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task GroupRequiresACollectionOnItsFirstContentRow(bool useAsync)
    {
        var template = Template(Inline("<t>@group</t>"), followingRows: """
            <row><c t="inlineStr"><is><t>Title</t></is></c></row>
            <row><c t="inlineStr"><is><t>{{items.Name}}</t></is></c></row>
            <row><c t="inlineStr"><is><t>@endgroup</t></is></c></row>
            """);
        var data = new { items = new[] { new { Name = "Joe" } } };

        var error = await Assert.ThrowsAsync<ArgumentOutOfRangeException>(() => Fill(template, data, useAsync));
        Assert.Contains("@group", error.Message);
        Assert.Contains("row 2", error.Message);
    }

    [Fact]
    public async Task ConsecutiveGroupsHaveIndependentIndicesAndEmptyGroupsEmitNoRows()
    {
        const string body = """
            <row><c t="inlineStr"><is><t>{{items.Name}}</t></is></c></row>
            <row><c t="inlineStr"><is><t>@endgroup</t></is></c></row>
            """;
        var start = Inline("<t>@group</t>");
        var template = Template(start, followingRows: body + "<row>" + start + "</row>" + body + "<row><c><v>8</v></c></row>");
        var sheet = await Fill(template, new { items = new[] { new { Name = "Joe" }, new { Name = "Ada" } } });
        Assert.Equal(["A1=Joe", "A2=Ada", "A3=Joe", "A4=Ada", "A5=8"],
            sheet.Descendants(Main + "c").Select(c => c.Attribute("r")!.Value + "=" + c.Value));
        var empty = await Fill(template, new { items = Array.Empty<object>() });
        Assert.Equal("A1", (string?)Assert.Single(empty.Descendants(Main + "c")).Attribute("r"));
    }

    [Fact]
    public async Task RepeatedFormulasUseActualListBounds()
    {
        var template = Template(Inline("<t>{{items.Name}}</t>") + Inline("<t>$=SUM(A{{$enumrowstart}}:A{{$enumrowend}})</t>"));
        var sheet = await Fill(template, new { items = new[] { new { Name = 1 }, new { Name = 2 } } });
        Assert.Equal(["SUM(A1:A2)", "SUM(A1:A2)"], sheet.Descendants(Main + "f").Select(f => f.Value));
    }

    [Fact]
    public async Task ExplicitDottedTextDoesNotInheritTheNestedNumberType()
    {
        var template = Template(Inline("<t>{{items.A.B}}</t>"));
        var item = new Dictionary<string, object?> { ["A"] = new { B = 12 }, ["A.B"] = "X" };
        var sheet = await Fill(template, new { items = new[] { item } });
        var cell = Assert.Single(sheet.Descendants(Main + "c"));
        Assert.Equal("inlineStr", (string?)cell.Attribute("t"));
        Assert.Equal("X", cell.Value);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task WorksheetAndCellMayReserveTheDefaultNamespace(bool reserveRoot)
    {
        var declaration = reserveRoot ? """xmlns="urn:other" """ : "";
        var xml = $"""
            <s:worksheet xmlns:s="{Main}" {declaration} xmlns:z="urn:sheet" xmlns:mc="{Mc}" mc:Ignorable="z">
              <s:sheetData z:flag="yes"><s:row><s:c xmlns="urn:other"><s:v>1</s:v></s:c></s:row></s:sheetData>
            </s:worksheet>
            """;
        var sheet = await Fill(Template("", worksheet: xml), new { }, reserveRoot);
        Assert.Equal("yes", (string?)sheet.Element(Main + "sheetData")!.Attribute(XName.Get("flag", "urn:sheet")));
        Assert.Equal("1", Assert.Single(sheet.Descendants(Main + "c")).Value);
    }

    [Fact]
    public async Task ConditionalFormattingFollowsTheListAndFooter()
    {
        var template = Template(Inline("<t>{{items.Name}}</t>"),
            followingRows: """<row><c t="inlineStr"><is><t>footer</t></is></c></row>""",
            tail: """<conditionalFormatting sqref="A1:A2 B2"><cfRule type="expression" priority="1"><formula>A1&gt;0</formula></cfRule></conditionalFormatting>""");
        var sheet = await Fill(template, new { items = new[] { new { Name = "Joe" }, new { Name = "Ada" } } });
        Assert.Equal("A1:A3 B3:B3", (string?)sheet.Element(Main + "conditionalFormatting")?.Attribute("sqref"));
    }

    private async Task<XElement> Merge(byte[] template, bool useAsync)
    {
        using var output = new MemoryStream();
        if (useAsync)
            await _templater.MergeSameCellsAsync(output, template);
        else
            _templater.MergeSameCells(output, template);

        using var result = new MemoryStream(output.ToArray());
        return XElement.Parse(SheetMarkupAssert.ReadSheetXml(result));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task MergeLimitsCompareCompleteRichTextAndFormulaValues(bool formula, bool useAsync)
    {
        string Item(int id)
        {
            var order = formula
                ? $"<c><f>{id}+1</f><v>{id + 1}</v></c>"
                : Inline($"<r><t>Order</t></r><r><rPr><b/></rPr><t>{id}</t></r>");
            return "<row>" + Inline("<t>Apple</t>") + order + "</row>";
        }

        var end = Inline("<t>@endmerge</t>");
        var template = Template(Inline("<t>@merge</t>") + Inline("<t>@mergelimit</t>"),
            followingRows: Item(1) + Item(1) + Item(2) + Item(2) + $"<row>{end}{end}</row>", dimension: "A1:B6");
        var sheet = await Merge(template, useAsync);
        Assert.Equal(["A1:A2", "A3:A4", "B1:B2", "B3:B4"],
            sheet.Descendants(Main + "mergeCell").Select(m => (string?)m.Attribute("ref")).OrderBy(r => r));
    }

    [Fact]
    public async Task MergeComparisonDoesNotTurnSplitTextOrFormulasIntoMarkers()
    {
        var template = Template(Inline("<r><t>@mer</t></r><r><t>ge</t></r>") + """<c t="str"><f>"@merge"</f><v>@merge</v></c>""",
            followingRows: """
                <row><c><v>1</v></c><c><v>2</v></c></row>
                <row><c><v>1</v></c><c><v>2</v></c></row>
                <row><c t="inlineStr"><is><t>@endmerge</t></is></c><c t="inlineStr"><is><t>@endmerge</t></is></c></row>
                """, dimension: "A1:B4");
        var sheet = await Merge(template, false);
        Assert.Empty(sheet.Descendants(Main + "mergeCell"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task EmptyCollectionDoesNotHideLaterRows(bool useAsync)
    {
        var template = Template(Inline("<t>{{a.Name}}</t>") + Inline("<t>{{b.Name}}</t>"));
        var empty = Array.Empty<object>();
        var people = new[] { new { Name = "Ada" }, new { Name = "Bob" } };
        var sheet = await Fill(template, new { a = empty, b = people }, useAsync);
        Assert.Equal(["", "Ada", "", "Bob"], sheet.Descendants(Main + "c").Select(c => c.Value));

        sheet = await Fill(template, new { a = people, b = empty }, useAsync);
        Assert.Equal(["Ada", "", "Bob", ""], sheet.Descendants(Main + "c").Select(c => c.Value));

        sheet = await Fill(template, new { a = empty, b = empty }, useAsync);
        Assert.Empty(sheet.Descendants(Main + "row"));
    }

    [Fact]
    public async Task EmptyTableDoesNotSupplyTheRowsOrSchemaOfTheNextCollection()
    {
        using var empty = new DataTable();
        empty.Columns.Add("Code");
        var template = Template(Inline("<t>@group</t>"), followingRows: """
            <row>
              <c t="inlineStr"><is><t>{{a.Code}}</t></is></c>
              <c t="inlineStr"><is><t>{{b.Name}}</t></is></c>
              <c t="inlineStr"><is><t>{{b.Code}}</t></is></c>
            </row>
            <row><c t="inlineStr"><is><t>@endgroup</t></is></c></row>
            """, dimension: "A1:C3");
        var sheet = await Fill(template, new { a = empty, b = new[] { new { Name = "Ada" }, new { Name = "Bob" } } });
        Assert.Equal(["", "Ada", "", "", "Bob", ""], sheet.Descendants(Main + "c").Select(c => c.Value));
    }

    [Fact]
    public async Task PaddingOnDirectivesDoesNotChangeTheSelectedBranchOrTrimItsBody()
    {
        const string block = "@if(N == 1) \n {{items.Name}} \n@elseif(N == 2) \nSecond\n  @else \nOther\n@endif";
        var template = Template(Inline($"<t>{block}</t>"));
        var items = new[] { new { N = 1, Name = "Ada" }, new { N = 2, Name = "Bob" }, new { N = 3, Name = "Eve" } };
        var sheet = await Fill(template, new { items });
        Assert.Equal([" Ada ", "Second", "Other"], sheet.Descendants(Main + "c").Select(c => c.Value));
    }

    private sealed class FormattedItem
    {
        [MiniExcelFormat("yyyy")]
        public Dictionary<string, object> Dates { get; } = new()
        {
            ["Day"] = new DateTime(2024, 2, 3),
            ["More"] = new Dictionary<string, object> { ["Day"] = new DateTime(2025, 2, 3) },
            ["Event"] = new DatedEvent()
        };

        [MiniExcelColumn(Format = "MM-dd")]
        public Dictionary<string, object> Info { get; } = new() { ["Day"] = new DateTime(2024, 2, 3) };

        public static string Label => "shared";
        public static readonly string Unit = "kg";
    }

    private sealed class DatedEvent
    {
        [MiniExcelFormat("MM")]
        public DateTime Day => new(2024, 2, 3);
    }

    [Fact]
    public async Task DictionaryDatesInheritTheNearestPropertyFormat()
    {
        var template = Template(Inline("<t>{{items.Dates.Day}}</t>") + Inline("<t>{{items.Dates.More.Day}}</t>") +
            Inline("<t>{{items.Dates.Event.Day}}</t>") + Inline("<t>{{items.Info.Day}}</t>"), dimension: "A1:D1");
        var sheet = await Fill(template, new { items = new[] { new FormattedItem() } });
        Assert.Equal(["2024", "2025", "02", "02-03"], sheet.Descendants(Main + "c").Select(c => c.Value));
    }

    [Fact]
    public async Task CollectionCanBindPublicStaticPropertiesAndFields()
    {
        var template = Template(Inline("<t>{{items.Label}}</t>") + Inline("<t>{{items.Unit}}</t>"));
        var sheet = await Fill(template, new { items = new[] { new FormattedItem(), new FormattedItem() } });
        Assert.Equal(["shared", "kg", "shared", "kg"], sheet.Descendants(Main + "c").Select(c => c.Value));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task OneShotSourceCanDriveTwoTemplateRows(bool useAsync)
    {
        var calls = 0;
        IEnumerable<object> ReadOnce()
        {
            if (++calls > 1)
                throw new InvalidOperationException("The source has already been read.");
            yield return new { Name = "Joe" };
            yield return new { Name = "Ada" };
        }
        var cell = Inline("<t>{{items.Name}}</t>");
        var sheet = await Fill(Template(cell, followingRows: "<row>" + cell + "</row>"), new { items = ReadOnce() }, useAsync);
        Assert.Equal(["Joe", "Ada", "Joe", "Ada"], sheet.Descendants(Main + "c").Select(c => c.Value));
        Assert.Equal(1, calls);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task CollectionsAlignByIndexRegardlessOfColumnOrder(bool reverse, bool useAsync)
    {
        var a = Inline("<t>{{a.Name}}</t>");
        var b = Inline("<t>{{b.Name}}</t>");
        var template = Template((reverse ? b + a : a + b) + Inline("<t>{{a.Name}} / {{b.Name}}</t>") +
            Inline("<t>$=SUM(A{{$enumrowstart}}:A{{$enumrowend}})</t>"),
            followingRows: "<row>" + Inline("<t>End</t>") + "</row>", dimension: "A1:D2");
        var data = new
        {
            a = new[] { new { Name = "Alice" } },
            b = new[] { new { Name = 10 }, new { Name = 20 }, new { Name = 30 } }
        };
        var sheet = await Fill(template, data, useAsync);
        var cells = sheet.Descendants(Main + "c").ToDictionary(c => (string)c.Attribute("r")!);
        var text = reverse ? "B" : "A";
        var number = reverse ? "A" : "B";
        Assert.Equal("Alice", cells[text + "1"].Value);
        Assert.Empty(cells[text + "2"].Elements());
        Assert.Empty(cells[text + "3"].Elements());
        Assert.Equal(["10", "20", "30"], Enumerable.Range(1, 3).Select(i => cells[number + i].Element(Main + "v")!.Value));
        Assert.Equal(["Alice / 10", " / 20", " / 30"], Enumerable.Range(1, 3).Select(i => cells["C" + i].Value));
        Assert.Equal("SUM(A1:A3)", cells["D3"].Element(Main + "f")?.Value);
        Assert.Equal("End", cells["A4"].Value);
        Assert.Equal("A1:D4", (string?)sheet.Element(Main + "dimension")?.Attribute("ref"));
    }

    [Fact]
    public async Task CollectionsInOneCellKeepNullPositionsAndReuseSinglePassInputs()
    {
        var reads = 0;
        IEnumerable<object?> ReadOnce()
        {
            if (++reads > 1)
                throw new InvalidOperationException();
            yield return null;
            yield return new { Name = "B2" };
            yield return new { Name = "B3" };
        }
        var cell = Inline("<t>{{a.Name}}/{{b.Name}}/{{c.Name}}</t>");
        var template = Template(cell, followingRows: "<row>" + cell + "</row>", dimension: "A1:A2");
        var sheet = await Fill(template, new
        {
            a = new[] { new { Name = "A1" }, new { Name = "A2" } },
            b = ReadOnce(),
            c = new[] { new { Name = "C1" } }
        });
        Assert.Equal(["A1//C1", "A2/B2/", "/B3/", "A1//C1", "A2/B2/", "/B3/"],
            sheet.Descendants(Main + "c").Select(c => c.Value));
        Assert.Equal(1, reads);
    }

    [Fact]
    public async Task GroupUsesTheSameItemIndexAcrossRowsAndCollections()
    {
        var template = Template(Inline("<t>@group</t>"), followingRows: """
            <row><c t="inlineStr"><is><t>{{a.Name}}</t></is></c></row>
            <row><c t="inlineStr"><is><t>{{b.Name}}/{{a.Name}}</t></is></c></row>
            <row><c t="inlineStr"><is><t>@endgroup</t></is></c></row>
            <row><c t="inlineStr"><is><t>End</t></is></c></row>
            """, dimension: "A1:A5");
        var sheet = await Fill(template, new
        {
            a = new[] { new { Name = "A1" } },
            b = new[] { new { Name = "B1" }, new { Name = "B2" }, new { Name = "B3" }, new { Name = "B4" } }
        });
        Assert.Equal(["A1", "B1/A1", "", "B2/", "", "B3/", "", "B4/", "End"],
            sheet.Descendants(Main + "c").Select(c => c.Value));
        Assert.Equal("A9", (string?)sheet.Descendants(Main + "c").Last().Attribute("r"));
        var dimension = sheet.Element(Main + "dimension")!.Attribute("ref")!.Value;
        Assert.True(int.Parse(dimension.Split(':')[1][1..]) >= 9, dimension);
    }

    [Fact]
    public async Task SingleItemGroupsKeepTheirOwnFieldsAcrossRows()
    {
        var groups = new[] { new { Id = 1, Name = "Tom" }, new { Id = 2, Name = "Sue" } }
            .GroupBy(item => item.Id).ToArray();
        var template = Template(Inline("<t>{{a.Id}}</t>") + Inline("<t>{{b.Id}}</t>"), followingRows: """
            <row><c t="inlineStr"><is><t>{{a.Name}}</t></is></c><c t="inlineStr"><is><t>{{b.Name}}</t></is></c></row>
            """, dimension: "A1:B2");
        var sheet = await Fill(template, new { a = groups[0], b = groups[1] });
        Assert.Equal(["1", "2", "Tom", "Sue"], sheet.Descendants(Main + "c").Select(c => c.Value));
    }

    [Fact]
    public async Task UnqualifiedConditionsKeepTheFirstNonEmptySource()
    {
        const string block = "@if(N == 1)\n{{a.Name}}\n@else\n{{b.Name}}\n@endif";
        var sheet = await Fill(Template(Inline($"<t>{block}</t>")), new
        {
            a = new[] { new { N = 1, Name = "Alice" } },
            b = new[] { new { N = 2, Name = "Bob" }, new { N = 1, Name = "Beth" } }
        });
        Assert.Equal(["Alice", "Beth"], sheet.Descendants(Main + "c").Select(c => c.Value));
    }
}
