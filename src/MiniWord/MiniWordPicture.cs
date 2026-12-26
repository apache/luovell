using System;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using MiniExcelLib.Core.Helpers;
using MiniSoftware.Common.Enums;
using MiniSoftware.Extensions;

namespace MiniSoftware
{
    public enum MiniWordPictureWrappingType
    {
        Inline,
        Anchor
    }

    public class MiniWordPicture
    {
        public MiniWordPicture(string path, long width = 0, long height = 0)
        {
            Path = path;
            Width = width;
            Height = height;
        }

        public MiniWordPicture(byte[] bytes, Extension extension, long width = 0, long height = 0)
        {
            Bytes = bytes;
            Extension = extension.ToString().FirstCharacterToLower();

            Width = width;
            Height = height;
        }

        private string _extension;

        public MiniWordPictureWrappingType WrappingType { get; set; } = MiniWordPictureWrappingType.Inline;

        public bool BehindDoc { get; set; } = false;
        public bool AllowOverlap { get; set; } = false;
        public long HorizontalPositionOffset { get; set; } = 0;
        public long VerticalPositionOffset { get; set; } = 0;

        public string Path { get; set; }

        public string Extension
        {
            get
            {
                if (!string.IsNullOrWhiteSpace(_extension))
                    return _extension;

                if (Path != null)
                    return System.IO.Path.GetExtension(Path).ToUpperInvariant().Replace(".", "");

                return string.Empty;
            }
            set => _extension = value;
        }

        internal PartTypeInfo GetImagePartType
        {
            get
            {
                switch (Extension.ToLower())
                {
                    case "bmp": return ImagePartType.Bmp;
                    case "emf": return ImagePartType.Emf;
                    case "ico": return ImagePartType.Icon;
                    case "jpg":
                    case "jpeg":
                        return ImagePartType.Jpeg;
                    case "pcx": return ImagePartType.Pcx;
                    case "png": return ImagePartType.Png;
                    case "svg": return ImagePartType.Svg;
                    case "tiff": return ImagePartType.Tiff;
                    case "wmf": return ImagePartType.Wmf;
                    default:
                        throw new NotSupportedException($"{_extension} is not supported");
                }
            }
        }

        public byte[] Bytes { get; set; }

        /// <summary>Requested width in pixels. Zero selects automatic sizing when the picture is inserted.</summary>
        public Int64Value Width { get; set; }

        /// <summary>Requested height in pixels. Zero selects automatic sizing when the picture is inserted.</summary>
        public Int64Value Height { get; set; }

        internal void GetExtent(byte[] bytes, out long cx, out long cy)
        {
            const long emusPerPixel = 9525;
            const long fallback = 400 * emusPerPixel;
            cx = checked((Width?.Value ?? 0) * emusPerPixel);
            cy = checked((Height?.Value ?? 0) * emusPerPixel);
            if (cx > 0 && cy > 0)
                return;

            var size = ImageSize.Read(bytes);
            if (!size.HasValue)
            {
                if (cx <= 0) cx = fallback;
                if (cy <= 0) cy = fallback;
                return;
            }

            // Scale in drawing units so a fractional pixel is rounded only once.
            var image = size.Value;
            if (cx > 0)
                cy = Scale(cx, image.Height, image.Width);
            else if (cy > 0)
                cx = Scale(cy, image.Width, image.Height);
            else
            {
                cx = image.Width * emusPerPixel;
                cy = image.Height * emusPerPixel;
            }
        }

        private static long Scale(long extent, int numerator, int denominator)
            => Math.Max(1L, (long)Math.Round((decimal)extent * numerator / denominator));
    }
}