using MiniWordFacade = MiniSoftware.MiniWord;

#pragma warning disable CS0618
namespace Apache.Luovell;

public static partial class Luovell
{
    public static class Word
    {
        public static void SaveAsByTemplate(string path, string templatePath, object value)
            => MiniWordFacade.SaveAsByTemplate(path, templatePath, value);

        public static void SaveAsByTemplate(string path, byte[] templateBytes, object value)
            => MiniWordFacade.SaveAsByTemplate(path, templateBytes, value);

        public static void SaveAsByTemplate(Stream stream, string templatePath, object value)
            => MiniWordFacade.SaveAsByTemplate(stream, templatePath, value);

        public static void SaveAsByTemplate(Stream stream, byte[] templateBytes, object value)
            => MiniWordFacade.SaveAsByTemplate(stream, templateBytes, value);

        public static Task SaveAsByTemplateAsync(Stream stream, byte[] templateBytes, object value, CancellationToken cancellationToken = default)
            => MiniWordFacade.SaveAsByTemplateAsync(stream, templateBytes, value, cancellationToken);

        public static Task SaveAsByTemplateAsync(Stream stream, string templatePath, object value, CancellationToken cancellationToken = default)
            => MiniWordFacade.SaveAsByTemplateAsync(stream, templatePath, value, cancellationToken);

        public static Task SaveAsByTemplateAsync(string path, string templatePath, object value, CancellationToken cancellationToken = default)
            => MiniWordFacade.SaveAsByTemplateAsync(path, templatePath, value, cancellationToken);

        public static Task SaveAsByTemplateAsync(string path, byte[] templateBytes, object value, CancellationToken cancellationToken = default)
            => MiniWordFacade.SaveAsByTemplateAsync(path, templateBytes, value, cancellationToken);
    }
}
#pragma warning restore CS0618
