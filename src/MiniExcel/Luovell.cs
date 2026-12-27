using System.Data;
using Apache.Luovell.OpenXml;
using Apache.Luovell.OpenXml.Editor;
using Apache.Luovell.OpenXml.FluentMapping;
using Apache.Luovell.OpenXml.Models;
using Apache.Luovell.OpenXml.Picture;
using MiniExcelDataReader = Apache.Luovell.Core.MiniExcelDataReaderBase;

namespace Apache.Luovell;

/// <summary>
/// Provides an instance-based entry point for Luovell spreadsheet operations.
/// </summary>
public sealed class Luovell
{
    public IEnumerable<T> Query<T>(
        string path,
        string? sheetName = null,
        ExcelType excelType = ExcelType.UNKNOWN,
        string startCell = "A1",
        IConfiguration? configuration = null,
        bool hasHeader = true) where T : class, new()
    {
        return MiniExcel.Query<T>(path, sheetName, excelType, startCell, configuration, hasHeader);
    }

    public IEnumerable<T> Query<T>(
        Stream stream,
        string? sheetName = null,
        ExcelType excelType = ExcelType.UNKNOWN,
        string startCell = "A1",
        IConfiguration? configuration = null,
        bool hasHeader = true) where T : class, new()
    {
        return MiniExcel.Query<T>(stream, sheetName, excelType, startCell, configuration, hasHeader);
    }

    public IEnumerable<T> Query<T>(string path, MappingRegistry registry) where T : class, new()
    {
        return MiniExcel.Query<T>(path, registry);
    }

    public IEnumerable<T> Query<T>(
        Stream stream,
        MappingRegistry registry,
        bool leaveOpen = false) where T : class, new()
    {
        return MiniExcel.Query<T>(stream, registry, leaveOpen);
    }

    public IEnumerable<dynamic> Query(
        string path,
        bool hasHeaderRow = false,
        string? sheetName = null,
        ExcelType excelType = ExcelType.UNKNOWN,
        string startCell = "A1",
        IConfiguration? configuration = null)
    {
        return MiniExcel.Query(path, hasHeaderRow, sheetName, excelType, startCell, configuration);
    }

    public IEnumerable<dynamic> Query(
        Stream stream,
        bool hasHeaderRow = false,
        string? sheetName = null,
        ExcelType excelType = ExcelType.UNKNOWN,
        string startCell = "A1",
        IConfiguration? configuration = null)
    {
        return MiniExcel.Query(stream, hasHeaderRow, sheetName, excelType, startCell, configuration);
    }

    public IAsyncEnumerable<T> QueryAsync<T>(
        string path,
        string? sheetName = null,
        ExcelType excelType = ExcelType.UNKNOWN,
        string startCell = "A1",
        IConfiguration? configuration = null,
        bool hasHeader = true,
        CancellationToken cancellationToken = default) where T : class, new()
    {
        return MiniExcel.QueryAsync<T>(
            path,
            sheetName,
            excelType,
            startCell,
            configuration,
            hasHeader,
            cancellationToken);
    }

    public IAsyncEnumerable<T> QueryAsync<T>(
        Stream stream,
        string? sheetName = null,
        ExcelType excelType = ExcelType.UNKNOWN,
        string startCell = "A1",
        IConfiguration? configuration = null,
        bool hasHeader = true,
        CancellationToken cancellationToken = default) where T : class, new()
    {
        return MiniExcel.QueryAsync<T>(
            stream,
            sheetName,
            excelType,
            startCell,
            configuration,
            hasHeader,
            cancellationToken);
    }

    public IAsyncEnumerable<T> QueryAsync<T>(
        string path,
        MappingRegistry registry,
        CancellationToken cancellationToken = default) where T : class, new()
    {
        return MiniExcel.QueryAsync<T>(path, registry, cancellationToken);
    }

    public IAsyncEnumerable<T> QueryAsync<T>(
        Stream stream,
        MappingRegistry registry,
        bool leaveOpen = false,
        CancellationToken cancellationToken = default) where T : class, new()
    {
        return MiniExcel.QueryAsync<T>(stream, registry, leaveOpen, cancellationToken);
    }

    public IAsyncEnumerable<dynamic> QueryAsync(
        string path,
        bool hasHeaderRow = false,
        string? sheetName = null,
        ExcelType excelType = ExcelType.UNKNOWN,
        string startCell = "A1",
        IConfiguration? configuration = null,
        CancellationToken cancellationToken = default)
    {
        return MiniExcel.QueryAsync(
            path,
            hasHeaderRow,
            sheetName,
            excelType,
            startCell,
            configuration,
            cancellationToken);
    }

    public IAsyncEnumerable<dynamic> QueryAsync(
        Stream stream,
        bool hasHeaderRow = false,
        string? sheetName = null,
        ExcelType excelType = ExcelType.UNKNOWN,
        string startCell = "A1",
        IConfiguration? configuration = null,
        CancellationToken cancellationToken = default)
    {
        return MiniExcel.QueryAsync(
            stream,
            hasHeaderRow,
            sheetName,
            excelType,
            startCell,
            configuration,
            cancellationToken);
    }

    public IEnumerable<dynamic> QueryRange(
        string path,
        bool useHeaderRow = false,
        string? sheetName = null,
        ExcelType excelType = ExcelType.UNKNOWN,
        string startCell = "A1",
        string endCell = "",
        IConfiguration? configuration = null)
    {
        return MiniExcel.QueryRange(path, useHeaderRow, sheetName, excelType, startCell, endCell, configuration);
    }

    public IEnumerable<dynamic> QueryRange(
        Stream stream,
        bool useHeaderRow = false,
        string? sheetName = null,
        ExcelType excelType = ExcelType.UNKNOWN,
        string startCell = "A1",
        string endCell = "",
        IConfiguration? configuration = null)
    {
        return MiniExcel.QueryRange(stream, useHeaderRow, sheetName, excelType, startCell, endCell, configuration);
    }

    public IEnumerable<dynamic> QueryRange(
        string path,
        bool useHeaderRow = false,
        string? sheetName = null,
        ExcelType excelType = ExcelType.UNKNOWN,
        int startRowIndex = 1,
        int startColumnIndex = 1,
        int? endRowIndex = null,
        int? endColumnIndex = null,
        IConfiguration? configuration = null)
    {
        return MiniExcel.QueryRange(
            path,
            useHeaderRow,
            sheetName,
            excelType,
            startRowIndex,
            startColumnIndex,
            endRowIndex,
            endColumnIndex,
            configuration);
    }

    public IEnumerable<dynamic> QueryRange(
        Stream stream,
        bool useHeaderRow = false,
        string? sheetName = null,
        ExcelType excelType = ExcelType.UNKNOWN,
        int startRowIndex = 1,
        int startColumnIndex = 1,
        int? endRowIndex = null,
        int? endColumnIndex = null,
        IConfiguration? configuration = null)
    {
        return MiniExcel.QueryRange(
            stream,
            useHeaderRow,
            sheetName,
            excelType,
            startRowIndex,
            startColumnIndex,
            endRowIndex,
            endColumnIndex,
            configuration);
    }

    public IEnumerable<dynamic> QueryTable(
        string path,
        string? sheetName = null,
        string tableName = "Table1")
    {
        return MiniExcel.QueryTable(path, sheetName, tableName);
    }

    public IEnumerable<dynamic> QueryTable(
        Stream stream,
        string? sheetName = null,
        string tableName = "Table1",
        bool leaveOpen = false)
    {
        return MiniExcel.QueryTable(stream, sheetName, tableName, leaveOpen);
    }

    public IEnumerable<T> QueryTable<T>(
        string path,
        string? sheetName = null,
        string tableName = "Table1") where T : class, new()
    {
        return MiniExcel.QueryTable<T>(path, sheetName, tableName);
    }

    public IEnumerable<T> QueryTable<T>(
        Stream stream,
        string? sheetName = null,
        string tableName = "Table1",
        bool leaveOpen = false) where T : class, new()
    {
        return MiniExcel.QueryTable<T>(stream, sheetName, tableName, leaveOpen);
    }

    [Obsolete("The use of QueryAsDataTable is not recommended, because it'll load all data into memory.")]
    public DataTable QueryAsDataTable(
        string path,
        bool useHeaderRow = true,
        string? sheetName = null,
        ExcelType excelType = ExcelType.UNKNOWN,
        string startCell = "A1",
        IConfiguration? configuration = null)
    {
        return MiniExcel.QueryAsDataTable(path, useHeaderRow, sheetName, excelType, startCell, configuration);
    }

    public MiniExcelDataReader GetReader(
        string path,
        bool hasHeaderRow = false,
        string? sheetName = null,
        ExcelType excelType = ExcelType.UNKNOWN,
        string startCell = "A1",
        IConfiguration? configuration = null)
    {
        return MiniExcel.GetReader(path, hasHeaderRow, sheetName, excelType, startCell, configuration);
    }

    public Task<MiniExcelDataReader> GetReaderAsync(
        string path,
        bool hasHeaderRow = false,
        string? sheetName = null,
        ExcelType excelType = ExcelType.UNKNOWN,
        string startCell = "A1",
        IConfiguration? configuration = null,
        CancellationToken cancellationToken = default)
    {
        return MiniExcel.GetReaderAsync(
            path,
            hasHeaderRow,
            sheetName,
            excelType,
            startCell,
            configuration,
            cancellationToken);
    }

    public int[] SaveAs(
        string path,
        object value,
        bool printHeader = true,
        string sheetName = "Sheet1",
        ExcelType excelType = ExcelType.UNKNOWN,
        IConfiguration? configuration = null,
        bool overwriteFile = false,
        IProgress<int>? progress = null)
    {
        return MiniExcel.SaveAsAsync(
            path,
            value,
            printHeader,
            sheetName,
            excelType,
            configuration,
            overwriteFile,
            progress).GetAwaiter().GetResult();
    }

    public int[] SaveAs(
        Stream stream,
        object value,
        bool printHeader = true,
        string sheetName = "Sheet1",
        ExcelType excelType = ExcelType.XLSX,
        IConfiguration? configuration = null,
        IProgress<int>? progress = null)
    {
        return MiniExcel.SaveAsAsync(
            stream,
            value,
            printHeader,
            sheetName,
            excelType,
            configuration,
            progress).GetAwaiter().GetResult();
    }

    public Task<int[]> SaveAsAsync(
        string path,
        object value,
        bool printHeader = true,
        string sheetName = "Sheet1",
        ExcelType excelType = ExcelType.UNKNOWN,
        IConfiguration? configuration = null,
        bool overwriteFile = false,
        IProgress<int>? progress = null,
        CancellationToken cancellationToken = default)
    {
        return MiniExcel.SaveAsAsync(
            path,
            value,
            printHeader,
            sheetName,
            excelType,
            configuration,
            overwriteFile,
            progress,
            cancellationToken);
    }

    public Task SaveAsAsync<T>(
        string path,
        IEnumerable<T> values,
        MappingRegistry registry,
        bool overwriteFile = false,
        CancellationToken cancellationToken = default) where T : class
    {
        return MiniExcel.SaveAsAsync(path, values, registry, overwriteFile, cancellationToken);
    }

    public Task SaveAsAsync<T>(
        Stream stream,
        IEnumerable<T> values,
        MappingRegistry registry,
        CancellationToken cancellationToken = default) where T : class
    {
        return MiniExcel.SaveAsAsync(stream, values, registry, cancellationToken);
    }

    public int Insert(
        string path,
        object value,
        string sheetName = "Sheet1",
        ExcelType excelType = ExcelType.UNKNOWN,
        IConfiguration? configuration = null,
        bool printHeader = true,
        bool overwriteSheet = false,
        IProgress<int>? progress = null)
    {
        return MiniExcel.InsertAsync(
            path,
            value,
            sheetName,
            excelType,
            configuration,
            printHeader,
            overwriteSheet,
            progress).GetAwaiter().GetResult();
    }

    public void SaveAsByTemplate(
        string path,
        string templatePath,
        object value,
        IConfiguration? configuration = null)
    {
        if (IsWordDocument(path) || IsWordDocument(templatePath))
        {
            if (configuration is not null)
                throw new ArgumentException("Word templates do not support Excel configuration.", nameof(configuration));

            MiniWord.SaveAsByTemplate(path, templatePath, value);
            return;
        }

        MiniExcel.SaveAsByTemplate(path, templatePath, value, configuration);
    }

    public void SaveAsByTemplate(
        string path,
        byte[] templateBytes,
        object value,
        IConfiguration? configuration = null)
    {
        if (IsWordDocument(path))
        {
            if (configuration is not null)
                throw new ArgumentException("Word templates do not support Excel configuration.", nameof(configuration));

            MiniWord.SaveAsByTemplate(path, templateBytes, value);
            return;
        }

        MiniExcel.SaveAsByTemplate(path, templateBytes, value, configuration);
    }

    public Task SaveAsByTemplateAsync(
        string path,
        string templatePath,
        object value,
        IConfiguration? configuration = null,
        CancellationToken cancellationToken = default)
    {
        if (IsWordDocument(path) || IsWordDocument(templatePath))
        {
            if (configuration is not null)
                throw new ArgumentException("Word templates do not support Excel configuration.", nameof(configuration));

            return MiniWord.SaveAsByTemplateAsync(path, templatePath, value, cancellationToken);
        }

        return MiniExcel.SaveAsByTemplateAsync(path, templatePath, value, configuration, cancellationToken);
    }

    public Task SaveAsByTemplateAsync(
        string path,
        byte[] templateBytes,
        object value,
        IConfiguration? configuration = null,
        CancellationToken cancellationToken = default)
    {
        if (IsWordDocument(path))
        {
            if (configuration is not null)
                throw new ArgumentException("Word templates do not support Excel configuration.", nameof(configuration));

            return MiniWord.SaveAsByTemplateAsync(path, templateBytes, value, cancellationToken);
        }

        if (cancellationToken != default)
            throw new ArgumentException("Excel byte-array templates do not support cancellation.", nameof(cancellationToken));

        return MiniExcel.SaveAsByTemplateAsync(path, templateBytes, value, configuration);
    }

    public Task SaveAsByTemplateAsync<T>(
        string outputPath,
        string templatePath,
        IEnumerable<T> values,
        MappingRegistry registry,
        CancellationToken cancellationToken = default) where T : class
    {
        return MiniExcel.SaveAsByTemplateAsync(outputPath, templatePath, values, registry, cancellationToken);
    }

    public void MergeSameCells(
        string mergedFilePath,
        string path,
        ExcelType excelType = ExcelType.XLSX,
        IConfiguration? configuration = null)
    {
        MiniExcel.MergeSameCells(mergedFilePath, path, excelType, configuration);
    }

    public List<string> GetSheetNames(string path, OpenXmlConfiguration? configuration = null)
    {
        return MiniExcel.GetSheetNames(path, configuration);
    }

    public List<SheetInfo> GetSheetInformations(string path, OpenXmlConfiguration? configuration = null)
    {
        return MiniExcel.GetSheetInformations(path, configuration);
    }

    public IList<ExcelRange> GetSheetDimensions(string path)
    {
        return MiniExcel.GetSheetDimensions(path);
    }

    public ICollection<string> GetColumns(
        string path,
        bool hasHeaderRow = false,
        string? sheetName = null,
        ExcelType excelType = ExcelType.UNKNOWN,
        string startCell = "A1",
        IConfiguration? configuration = null)
    {
        return MiniExcel.GetColumns(path, hasHeaderRow, sheetName, excelType, startCell, configuration);
    }

    public CommentResultSet RetrieveComments(string path, string? sheetName = null)
    {
        return MiniExcel.RetrieveComments(path, sheetName);
    }

    public IEnumerable<ExcelCell> QueryCellsWithMetadata(string path, string? sheetName = null)
    {
        return MiniExcel.QueryCellsWithMetadata(path, sheetName);
    }

    public OpenXmlEditingPipeline StartEditingPipeline(string path)
    {
        return MiniExcel.StartEditingPipeline(path);
    }

    public OpenXmlEditingPipeline StartEditingPipeline(Stream stream, bool leaveOpen = false)
    {
        return MiniExcel.StartEditingPipeline(stream, leaveOpen);
    }

    public void AddPicture(string path, params MiniExcelPicture[] images)
    {
        MiniExcel.AddPicture(path, images);
    }

    public void AddPicture(Stream stream, params MiniExcelPicture[] images)
    {
        MiniExcel.AddPicture(stream, images);
    }

    public int CopyAndAddSheet(
        string inputFile,
        string outputFile,
        object value,
        string sheetName = "Sheet1",
        bool printHeader = true,
        bool overwriteFile = false,
        bool overwriteSheet = false,
        OpenXmlConfiguration? configuration = null,
        IProgress<int>? progress = null)
    {
        return MiniExcel.CopyAndAddSheetAsync(
            inputFile,
            outputFile,
            value,
            sheetName,
            printHeader,
            overwriteFile,
            overwriteSheet,
            configuration,
            progress).GetAwaiter().GetResult();
    }

    public void ConvertCsvToXlsx(string csv, string xlsx)
    {
        MiniExcel.ConvertCsvToXlsx(csv, xlsx);
    }

    public void ConvertXlsxToCsv(string xlsx, string csv)
    {
        MiniExcel.ConvertXlsxToCsv(xlsx, csv);
    }

    public void ConvertToPdf(
        string inputPath,
        string outputPath,
        MiniPdfConversionOptions? options = null)
    {
        MiniPdf.ConvertToPdf(inputPath, outputPath, options);
    }

    public byte[] ConvertToPdf(
        string inputPath,
        MiniPdfConversionOptions? options = null)
    {
        return MiniPdf.ConvertToPdf(inputPath, options);
    }

    public byte[] ConvertToPdf(
        Stream inputStream,
        MiniPdfConversionOptions? options = null)
    {
        return MiniPdf.ConvertToPdf(inputStream, options);
    }

    public void ConvertToPdf(
        Stream inputStream,
        Stream outputStream,
        MiniPdfConversionOptions? options = null)
    {
        MiniPdf.ConvertToPdf(inputStream, outputStream, options);
    }

    public void RegisterFont(string name, byte[] fontData)
    {
        MiniPdf.RegisterFont(name, fontData);
    }

    public void ClearRegisteredFonts()
    {
        MiniPdf.ClearRegisteredFonts();
    }

    private static bool IsWordDocument(string? path)
    {
        var extension = Path.GetExtension(path);
        return string.Equals(extension, ".docx", StringComparison.OrdinalIgnoreCase)
            || string.Equals(extension, ".dotx", StringComparison.OrdinalIgnoreCase);
    }
}
