using MiniPdfFacade = MiniSoftware.MiniPdf;
using MiniSoftware;

#pragma warning disable CS0618
namespace Apache.Luovell;

public static partial class Luovell
{
    public static class Pdf
    {
        public static void RegisterFont(string name, byte[] fontData)
            => MiniPdfFacade.RegisterFont(name, fontData);

        public static void ClearRegisteredFonts()
            => MiniPdfFacade.ClearRegisteredFonts();

        public static void ConvertToPdf(string inputPath, string outputPath, MiniPdfConversionOptions? options = null)
            => MiniPdfFacade.ConvertToPdf(inputPath, outputPath, options);

        public static byte[] ConvertToPdf(string inputPath, MiniPdfConversionOptions? options = null)
            => MiniPdfFacade.ConvertToPdf(inputPath, options);

        public static byte[] ConvertToPdf(Stream inputStream, MiniPdfConversionOptions? options = null)
            => MiniPdfFacade.ConvertToPdf(inputStream, options);

        public static void ConvertToPdf(Stream inputStream, Stream outputStream, MiniPdfConversionOptions? options = null)
            => MiniPdfFacade.ConvertToPdf(inputStream, outputStream, options);
    }
}
#pragma warning restore CS0618
