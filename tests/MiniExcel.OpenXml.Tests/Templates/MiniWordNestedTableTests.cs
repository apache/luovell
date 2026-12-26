using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using MiniSoftware;

namespace MiniExcelLib.OpenXml.Tests.Templates;

public class MiniWordNestedTableTests
{
    [Fact]
    public void InnerListRepeatsOnlyTheStyledRowBetweenItsHeaderAndFooter()
    {
        var detail = Row("{{pContent.item}}");
        detail.PrependChild(new TableRowProperties(new CantSplit()));
        detail.GetFirstChild<TableCell>()!.PrependChild(new TableCellProperties(new Shading { Fill = "ABCDEF" }));
        var inner = new Table(Row("Header"), detail, Row("Footer"));
        var body = Render(new Body(OuterTable("Reply", inner)), new
        {
            pContent = new[] { new { item = "Line 1" }, new { item = "Line 2" } }
        });

        var outer = Assert.Single(body.Elements<Table>());
        var parent = Assert.Single(outer.Elements<TableRow>());
        Assert.Equal("Reply", parent.Elements<TableCell>().First().InnerText);
        var nested = Assert.Single(parent.Elements<TableCell>().Last().Elements<Table>());
        var rows = nested.Elements<TableRow>().ToArray();
        Assert.Equal(new[] { "Header", "Line 1", "Line 2", "Footer" }, rows.Select(row => row.InnerText));
        foreach (var row in rows.Skip(1).Take(2))
        {
            Assert.Single(row.Descendants<CantSplit>());
            Assert.Equal("ABCDEF", Assert.Single(row.Descendants<Shading>()).Fill!.Value);
        }
    }

    [Fact]
    public void ForeachKeepsEachInnerListWithItsParentIncludingEmptyLists()
    {
        var template = new Body(
            ParagraphOf("@foreach {{Orders}}"),
            OuterTable("{{Name}}", new Table(Row("{{Lines.Item}}"))),
            ParagraphOf("@endforeach"),
            ParagraphOf("After"));
        var body = Render(template, Orders());

        Assert.Equal("After", body.LastChild!.InnerText);
        Assert.Collection(body.Elements<Table>(),
            table => AssertOrder(Assert.Single(table.Elements<TableRow>()), "A", "Pen", "Paper"),
            table => AssertOrder(Assert.Single(table.Elements<TableRow>()), "B"),
            table => AssertOrder(Assert.Single(table.Elements<TableRow>()), "C", "Ink"));
    }

    [Theory]
    [InlineData("{{Lines.Item}}")]
    [InlineData("{{Orders.Lines.Item}}")]
    public void RepeatedOuterRowsUseTheCurrentOrderForNestedRows(string itemTag)
    {
        var table = OuterTable("{{Orders.Name}}", new Table(Row("Order {{Orders.Name}}"), Row(itemTag)));
        table.Append(Row("Total"));
        var body = Render(new Body(table), Orders());

        Assert.Collection(Assert.Single(body.Elements<Table>()).Elements<TableRow>(),
            row => AssertOrder(row, "A", "Order A", "Pen", "Paper"),
            row => AssertOrder(row, "B", "Order B"),
            row => AssertOrder(row, "C", "Order C", "Ink"),
            row => Assert.Equal("Total", row.InnerText));
    }

    [Fact]
    public void ForeachInsideACellStopsAtItsOwnEndMarker()
    {
        var cell = new TableCell(ParagraphOf("@foreach {{Lines}}"), new Table(Row("{{Item}}")),
            ParagraphOf("@endforeach"), ParagraphOf("End"));
        var template = new Body(ParagraphOf("@foreach {{Orders}}"),
            new Table(new TableRow(new TableCell(ParagraphOf("{{Name}}")), cell)),
            ParagraphOf("@endforeach"));

        var body = Render(template, Orders());

        Assert.Equal(new[] { "APenPaperEnd", "BEnd", "CInkEnd" },
            body.Elements<Table>().Select(table => table.InnerText));
    }

    private static object Orders() => new
    {
        Orders = new[]
        {
            new { Name = "A", Lines = new object[] { new { Item = "Pen" }, new { Item = "Paper" } } },
            new { Name = "B", Lines = Array.Empty<object>() },
            new { Name = "C", Lines = new object[] { new { Item = "Ink" } } }
        }
    };

    private static void AssertOrder(TableRow row, string name, params string[] items)
    {
        var cells = row.Elements<TableCell>().ToArray();
        Assert.Equal(name, cells[0].InnerText);
        var inner = Assert.Single(cells[1].Elements<Table>());
        Assert.Equal(items, inner.Elements<TableRow>().Select(line => line.InnerText));
    }

    private static Paragraph ParagraphOf(string text) => new(new Run(new Text(text)));
    private static TableRow Row(string text) => new(new TableCell(ParagraphOf(text)));
    private static Table OuterTable(string label, Table inner) => new(new TableRow(
        new TableCell(ParagraphOf(label)), new TableCell(inner, new Paragraph())));

    private static Body Render(Body body, object data)
    {
        using var template = new MemoryStream();
        using (var document = WordprocessingDocument.Create(template, WordprocessingDocumentType.Document))
            document.AddMainDocumentPart().Document = new Document(body);

        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template.ToArray(), data);
        output.Position = 0;
        using var result = WordprocessingDocument.Open(output, false);
        return result.MainDocumentPart!.Document.Body!;
    }
}
