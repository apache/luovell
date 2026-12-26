namespace MiniSoftware
{
    using DocumentFormat.OpenXml;
    using DocumentFormat.OpenXml.Packaging;
    using System;
    using System.IO;

    public static partial class MiniWord
    {
        /// <summary>Creates a DOCX file from Markdown text.</summary>
        public static void SaveAsByMarkdown(string path, string markdown)
        {
            if (markdown == null) throw new ArgumentNullException(nameof(markdown));

            using (var stream = File.Create(path))
                SaveAsByMarkdown(stream, markdown);
        }

        /// <summary>Writes a DOCX document from Markdown text and leaves the output stream open.</summary>
        public static void SaveAsByMarkdown(this Stream stream, string markdown)
        {
            if (stream == null) throw new ArgumentNullException(nameof(stream));
            if (markdown == null) throw new ArgumentNullException(nameof(markdown));

            // Open XML needs a seekable package even when the destination is write-only.
            using (var buffer = new MemoryStream())
            {
                using (var document = WordprocessingDocument.Create(buffer, WordprocessingDocumentType.Document))
                    new MarkdownWriter(document.AddMainDocumentPart()).Write(markdown);

                buffer.Position = 0;
                buffer.CopyTo(stream);
            }
        }
    }
}
