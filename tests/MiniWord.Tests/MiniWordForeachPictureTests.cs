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

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing.Wordprocessing;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Apache.Luovell;
using Apache.Luovell.Common.Enums;
using MiniWordTests;
using Xunit;
using Blip = DocumentFormat.OpenXml.Drawing.Blip;

namespace Apache.Luovell.Tests.Word;

public class MiniWordForeachPictureTests
{
    [Fact]
    public void NestedPicturesKeepTheirRowOrderAndSeparator()
    {
        var firstPath = PathHelper.GetFile("DemoLogo.png");
        var secondBytes = File.ReadAllBytes(PathHelper.GetFile("TestBasicImage.png"));
        var first = new MiniWordPicture(firstPath, 180, 180);
        var second = new MiniWordPicture(secondBytes, Extension.Png) { WrappingType = MiniWordPictureWrappingType.Anchor };

        using var output = Render(
            Row("A", Item(first, "   "), Item(second)),
            Row("B", Item("before", ": "), Item(second, " / "), Item("after")));
        using var document = WordprocessingDocument.Open(output, false);
        var part = document.MainDocumentPart!;
        var rows = part.Document.Descendants<TableRow>().ToArray();
        Assert.Equal(2, rows.Length);
        Assert.Equal("A   ", string.Concat(rows[0].Descendants<Text>().Select(t => t.Text)));
        Assert.Equal("Bbefore:  / after", string.Concat(rows[1].Descendants<Text>().Select(t => t.Text)));
        var drawings = rows[0].Descendants<Drawing>().ToArray();
        Assert.Equal(2, drawings.Length);
        Assert.NotNull(drawings[0].GetFirstChild<Inline>());
        Assert.NotNull(drawings[1].GetFirstChild<Anchor>());
        var separator = Assert.IsType<Text>(drawings[0].NextSibling());
        Assert.Equal("   ", separator.Text);
        Assert.Equal(SpaceProcessingModeValues.Preserve, separator.Space!.Value);
        Assert.Same(drawings[1], separator.NextSibling());
        Assert.Equal(File.ReadAllBytes(firstPath), ImageBytes(part, drawings[0]));
        Assert.Equal(secondBytes, ImageBytes(part, drawings[1]));

        var mixed = Assert.Single(rows[1].Descendants<Drawing>());
        Assert.Equal(secondBytes, ImageBytes(part, mixed));
        Assert.Equal("before: ", Assert.IsType<Text>(mixed.PreviousSibling()).Text);
        Assert.Equal(" / after", Assert.IsType<Text>(mixed.NextSibling()).Text);
    }

    [Fact]
    public void NestedTextUsesThePreviousVisibleItemsSeparator()
    {
        using var output = Render(Row("A", Item("abc", ", "), Item(""), Item("def")));
        using var document = WordprocessingDocument.Open(output, false);
        var row = Assert.Single(document.MainDocumentPart!.Document.Descendants<TableRow>());
        Assert.Equal("abc, def", row.Elements<TableCell>().Last().InnerText);
        Assert.Empty(row.Descendants<Drawing>());
    }

    [Fact]
    public void PicturePlaceholderInNestedTextStaysLiteral()
    {
        const string literal = "{{HPImages.Images.Private}}";
        var item = Item(literal);
        item.Value["Private"] = new MiniWordPicture(PathHelper.GetFile("DemoLogo.png"), 180, 180);

        using var output = Render(Row("A", item));
        using var document = WordprocessingDocument.Open(output, false);
        var part = document.MainDocumentPart!;
        Assert.Empty(part.ImageParts);
        Assert.Empty(part.Document.Descendants<Drawing>());
        Assert.Equal(literal, part.Document.Descendants<TableCell>().Last().InnerText);
    }

    [Fact]
    public void NestedPicturesRespectConditionalVisibility()
    {
        var hidden = Item(new MiniWordPicture(PathHelper.GetFile("DemoLogo.png"), 180, 180));
        hidden.Value["Show"] = false;
        var bytes = File.ReadAllBytes(PathHelper.GetFile("TestBasicImage.png"));
        var visible = Item(new MiniWordPicture(bytes, Extension.Png));
        visible.Value["Show"] = true;

        using var output = Render(
            "{{if({{HPImages.Images.Show}},==,true)if{{HPImages.Images.Image}}endif}}",
            Row("A", hidden, visible));
        using var document = WordprocessingDocument.Open(output, false);
        var part = document.MainDocumentPart!;
        var cell = part.Document.Descendants<TableCell>().Last();
        Assert.Empty(cell.InnerText);
        Assert.Single(part.ImageParts);
        Assert.Equal(bytes, ImageBytes(part, Assert.Single(cell.Descendants<Drawing>())));
    }

    [Fact]
    public void OnlyTheTemplateCanRequestAPictureBesideLiteralText()
    {
        const string literal = "{{HPImages.Images.Photo}}";
        var item = Item(literal);
        item.Value["Photo"] = new MiniWordPicture(PathHelper.GetFile("DemoLogo.png"), 180, 180);

        using var output = Render("{{HPImages.Images.Image}} " + literal, Row("A", item));
        using var document = WordprocessingDocument.Open(output, false);
        var cell = document.MainDocumentPart!.Document.Descendants<TableCell>().Last();
        Assert.Equal(literal + " ", cell.InnerText);
        Assert.Single(cell.Descendants<Drawing>());
    }

    private static byte[] ImageBytes(MainDocumentPart part, Drawing drawing)
    {
        var id = Assert.Single(drawing.Descendants<Blip>()).Embed!.Value!;
        using var stream = Assert.IsType<ImagePart>(part.GetPartById(id)).GetStream();
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        return buffer.ToArray();
    }

    private static MiniWordForeach Item(object image, string separator = "|") => new()
    {
        Value = new Dictionary<string, object> { ["Image"] = image },
        Separator = separator
    };

    private static Dictionary<string, object> Row(string name, params MiniWordForeach[] items) => new()
    {
        ["Name"] = name,
        ["Images"] = items.ToList()
    };

    private static MemoryStream Render(params Dictionary<string, object>[] rows) =>
        Render("{{HPImages.Images.Image}}", rows);

    private static MemoryStream Render(string content, params Dictionary<string, object>[] rows)
    {
        static TableCell Cell(string text) => new(WordTemplate.Paragraph(text));

        var row = new TableRow(Cell("{{HPImages.Name}}"), Cell("{{foreach" + content + "endforeach}}"));
        var template = WordTemplate.Create(new Table(row));
        var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template, new Dictionary<string, object> { ["HPImages"] = rows });
        output.Position = 0;
        return output;
    }
}
