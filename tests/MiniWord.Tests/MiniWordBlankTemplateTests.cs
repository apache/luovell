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

using System.IO.Compression;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace Apache.Luovell.Tests.Word;

public class MiniWordBlankTemplateTests
{
    [Fact]
    public void ZeroByteTemplateProducesABlankDocument()
    {
        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, Array.Empty<byte>(), new { Name = "Ada" });

        AssertBlankDocument(output);
    }

    [Fact]
    public async Task EmptyPackageProducesABlankDocument()
    {
        using var template = new MemoryStream();
        WordprocessingDocument.Create(template, WordprocessingDocumentType.Document).Dispose();

        using var output = new MemoryStream();
        await MiniWord.SaveAsByTemplateAsync(output, template.ToArray(), new { });

        AssertBlankDocument(output);
    }

    [Fact]
    public void DocumentWithoutBodyKeepsItsHeaderAndFooter()
    {
        using var template = new MemoryStream();
        using (var word = WordprocessingDocument.Create(template, WordprocessingDocumentType.Document))
        {
            var main = word.AddMainDocumentPart();
            main.Document = new Document();
            var header = main.AddNewPart<HeaderPart>();
            header.Header = new Header(WordTemplate.Paragraph("{{Name}}"));
            var footer = main.AddNewPart<FooterPart>();
            footer.Footer = new Footer(WordTemplate.Paragraph("{{Name}}"));
        }

        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template.ToArray(), new { Name = "Ada" });

        output.Position = 0;
        using var result = WordprocessingDocument.Open(output, false);
        Assert.NotNull(result.MainDocumentPart!.Document.Body);
        Assert.Equal("Ada", Assert.Single(result.MainDocumentPart.HeaderParts).Header.InnerText);
        Assert.Equal("Ada", Assert.Single(result.MainDocumentPart.FooterParts).Footer.InnerText);
    }

    [Fact]
    public void DocumentWithAlternateBodiesKeepsBothBranches()
    {
        using var template = new MemoryStream();
        using (var word = WordprocessingDocument.Create(template, WordprocessingDocumentType.Document))
        {
            var choice = new AlternateContentChoice(new Body(WordTemplate.Paragraph("Choice {{Name}}")))
            {
                Requires = "w14"
            };
            var fallback = new AlternateContentFallback(new Body(WordTemplate.Paragraph("Fallback {{Name}}")));
            var document = new Document(new AlternateContent(choice, fallback));
            document.AddNamespaceDeclaration("w14", "http://schemas.microsoft.com/office/word/2010/wordml");
            word.AddMainDocumentPart().Document = document;
            Assert.Empty(new OpenXmlValidator().Validate(word));
        }

        using var output = new MemoryStream();
        MiniWord.SaveAsByTemplate(output, template.ToArray(), new { Name = "Ada" });

        output.Position = 0;
        using var result = WordprocessingDocument.Open(output, false);
        Assert.Empty(new OpenXmlValidator().Validate(result));
        var root = result.MainDocumentPart!.Document;
        Assert.Null(root.Body);
        var alternate = Assert.Single(root.Elements<AlternateContent>());
        Assert.Equal("Choice Ada", Assert.Single(alternate.Elements<AlternateContentChoice>()).InnerText);
        Assert.Equal("Fallback Ada", Assert.Single(alternate.Elements<AlternateContentFallback>()).InnerText);
    }

    [Fact]
    public void NonEmptyArchiveWithoutAMainPartIsRejected()
    {
        using var template = new MemoryStream();
        using (var zip = new ZipArchive(template, ZipArchiveMode.Create, leaveOpen: true))
            zip.CreateEntry("other.txt");

        using var output = new MemoryStream();
        Assert.Throws<InvalidDataException>(() => MiniWord.SaveAsByTemplate(output, template.ToArray(), new { }));
        Assert.Equal(0, output.Length);
    }

    private static void AssertBlankDocument(Stream output)
    {
        output.Position = 0;
        using var word = WordprocessingDocument.Open(output, false);
        Assert.Empty(new OpenXmlValidator().Validate(word));
        Assert.Equal(string.Empty, word.MainDocumentPart!.Document.Body!.InnerText);
    }
}
