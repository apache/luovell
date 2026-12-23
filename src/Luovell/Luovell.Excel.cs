using System.Data;
using MiniExcelLib;
using MiniExcelLib.Core;
using MiniExcelLib.Core.Abstractions;
using MiniExcelLib.OpenXml;
using MiniExcelLib.OpenXml.Models;
using MiniExcelLib.OpenXml.Picture;
using MiniExcelLibs;
using MiniExcelDataReader = MiniExcelLib.Core.MiniExcelDataReaderBase;
using MiniExcelFacade = MiniExcelLibs.MiniExcel;

#pragma warning disable CS0618
namespace Apache.Luovell;

public static partial class Luovell
{
    public static class Excel
    {
        public static readonly MiniExcelExporterProvider Exporters = MiniExcelV2.Exporters;
        public static readonly MiniExcelImporterProvider Importers = MiniExcelV2.Importers;
        public static readonly MiniExcelTemplaterProvider Templaters = MiniExcelV2.Templaters;
        public static readonly MiniExcelEditorProvider Editors = MiniExcelV2.Editors;

        public static void AddPicture(string path, params MiniExcelPicture[] images)
            => MiniExcelFacade.AddPicture(path, images);

        public static void AddPicture(Stream excelStream, params MiniExcelPicture[] images)
            => MiniExcelFacade.AddPicture(excelStream, images);

        public static Task AddPictureAsync(string path, CancellationToken cancellationToken = default, params MiniExcelPicture[] images)
            => MiniExcelFacade.AddPictureAsync(path, cancellationToken, images);

        public static Task AddPictureAsync(Stream excelStream, CancellationToken cancellationToken = default, params MiniExcelPicture[] images)
            => MiniExcelFacade.AddPictureAsync(excelStream, cancellationToken, images);

        public static MiniExcelDataReader GetReader(string path, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null)
            => MiniExcelFacade.GetReader(path, useHeaderRow, sheetName, excelType, startCell, configuration);

        public static MiniExcelDataReader GetReader(Stream stream, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null)
            => MiniExcelFacade.GetReader(stream, useHeaderRow, sheetName, excelType, startCell, configuration);

        public static int Insert(string path, object value, string sheetName = "Sheet1", ExcelType excelType = ExcelType.UNKNOWN, IConfiguration? configuration = null, bool printHeader = true, bool overwriteSheet = false)
            => MiniExcelFacade.Insert(path, value, sheetName, excelType, configuration, printHeader, overwriteSheet);

        public static int Insert(Stream stream, object value, string sheetName = "Sheet1", ExcelType excelType = ExcelType.XLSX, IConfiguration? configuration = null, bool printHeader = true, bool overwriteSheet = false)
            => MiniExcelFacade.Insert(stream, value, sheetName, excelType, configuration, printHeader, overwriteSheet);

        public static Task<int> InsertAsync(string path, object value, string sheetName = "Sheet1", ExcelType excelType = ExcelType.UNKNOWN, IConfiguration? configuration = null, bool printHeader = true, bool overwriteSheet = false, IProgress<int>? progress = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.InsertAsync(path, value, sheetName, excelType, configuration, printHeader, overwriteSheet, progress, cancellationToken);

        public static Task<int> InsertAsync(Stream stream, object value, string sheetName = "Sheet1", ExcelType excelType = ExcelType.XLSX, IConfiguration? configuration = null, bool printHeader = true, bool overwriteSheet = false, IProgress<int>? progress = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.InsertAsync(stream, value, sheetName, excelType, configuration, printHeader, overwriteSheet, progress, cancellationToken);

        public static int[] SaveAs(string path, object value, bool printHeader = true, string sheetName = "Sheet1", ExcelType excelType = ExcelType.UNKNOWN, IConfiguration? configuration = null, bool overwriteFile = false)
            => MiniExcelFacade.SaveAs(path, value, printHeader, sheetName, excelType, configuration, overwriteFile);

        public static int[] SaveAs(Stream stream, object value, bool printHeader = true, string sheetName = "Sheet1", ExcelType excelType = ExcelType.XLSX, IConfiguration? configuration = null)
            => MiniExcelFacade.SaveAs(stream, value, printHeader, sheetName, excelType, configuration);

        public static Task<int[]> SaveAsAsync(string path, object value, bool printHeader = true, string sheetName = "Sheet1", ExcelType excelType = ExcelType.UNKNOWN, IConfiguration? configuration = null, bool overwriteFile = false, IProgress<int>? progress = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.SaveAsAsync(path, value, printHeader, sheetName, excelType, configuration, overwriteFile, progress, cancellationToken);

        public static Task<int[]> SaveAsAsync(Stream stream, object value, bool printHeader = true, string sheetName = "Sheet1", ExcelType excelType = ExcelType.XLSX, IConfiguration? configuration = null, IProgress<int>? progress = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.SaveAsAsync(stream, value, printHeader, sheetName, excelType, configuration, progress, cancellationToken);

        public static IEnumerable<T> Query<T>(string path, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null, bool hasHeader = true) where T : class, new()
            => MiniExcelFacade.Query<T>(path, sheetName, excelType, startCell, configuration, hasHeader);

        public static IEnumerable<T> Query<T>(Stream stream, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null, bool hasHeader = true) where T : class, new()
            => MiniExcelFacade.Query<T>(stream, sheetName, excelType, startCell, configuration, hasHeader);

        public static IEnumerable<dynamic> Query(string path, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null)
            => MiniExcelFacade.Query(path, useHeaderRow, sheetName, excelType, startCell, configuration);

        public static IEnumerable<dynamic> Query(Stream stream, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null)
            => MiniExcelFacade.Query(stream, useHeaderRow, sheetName, excelType, startCell, configuration);

        public static IAsyncEnumerable<T> QueryAsync<T>(string path, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null, bool hasHeader = true, CancellationToken cancellationToken = default) where T : class, new()
            => MiniExcelFacade.QueryAsync<T>(path, sheetName, excelType, startCell, configuration, hasHeader, cancellationToken);

        public static IAsyncEnumerable<T> QueryAsync<T>(Stream stream, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null, bool hasHeader = true, CancellationToken cancellationToken = default) where T : class, new()
            => MiniExcelFacade.QueryAsync<T>(stream, sheetName, excelType, startCell, configuration, hasHeader, cancellationToken);

        public static IAsyncEnumerable<dynamic> QueryAsync(string path, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.QueryAsync(path, useHeaderRow, sheetName, excelType, startCell, configuration, cancellationToken);

        public static IAsyncEnumerable<dynamic> QueryAsync(Stream stream, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.QueryAsync(stream, useHeaderRow, sheetName, excelType, startCell, configuration, cancellationToken);

        public static IEnumerable<dynamic> QueryRange(string path, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", string endCell = "", IConfiguration? configuration = null)
            => MiniExcelFacade.QueryRange(path, useHeaderRow, sheetName, excelType, startCell, endCell, configuration);

        public static IEnumerable<dynamic> QueryRange(Stream stream, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", string endCell = "", IConfiguration? configuration = null)
            => MiniExcelFacade.QueryRange(stream, useHeaderRow, sheetName, excelType, startCell, endCell, configuration);

        public static IEnumerable<dynamic> QueryRange(string path, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, int startRowIndex = 1, int startColumnIndex = 1, int? endRowIndex = null, int? endColumnIndex = null, IConfiguration? configuration = null)
            => MiniExcelFacade.QueryRange(path, useHeaderRow, sheetName, excelType, startRowIndex, startColumnIndex, endRowIndex, endColumnIndex, configuration);

        public static IEnumerable<dynamic> QueryRange(Stream stream, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, int startRowIndex = 1, int startColumnIndex = 1, int? endRowIndex = null, int? endColumnIndex = null, IConfiguration? configuration = null)
            => MiniExcelFacade.QueryRange(stream, useHeaderRow, sheetName, excelType, startRowIndex, startColumnIndex, endRowIndex, endColumnIndex, configuration);

        public static IAsyncEnumerable<dynamic> QueryRangeAsync(string path, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", string endCell = "", IConfiguration? configuration = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.QueryRangeAsync(path, useHeaderRow, sheetName, excelType, startCell, endCell, configuration, cancellationToken);

        public static IAsyncEnumerable<dynamic> QueryRangeAsync(Stream stream, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", string endCell = "", IConfiguration? configuration = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.QueryRangeAsync(stream, useHeaderRow, sheetName, excelType, startCell, endCell, configuration, cancellationToken);

        public static IAsyncEnumerable<dynamic> QueryRangeAsync(string path, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, int startRowIndex = 1, int startColumnIndex = 1, int? endRowIndex = null, int? endColumnIndex = null, IConfiguration? configuration = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.QueryRangeAsync(path, useHeaderRow, sheetName, excelType, startRowIndex, startColumnIndex, endRowIndex, endColumnIndex, configuration, cancellationToken);

        public static IAsyncEnumerable<dynamic> QueryRangeAsync(Stream stream, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, int startRowIndex = 1, int startColumnIndex = 1, int? endRowIndex = null, int? endColumnIndex = null, IConfiguration? configuration = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.QueryRangeAsync(stream, useHeaderRow, sheetName, excelType, startRowIndex, startColumnIndex, endRowIndex, endColumnIndex, configuration, cancellationToken);

        public static void SaveAsByTemplate(string path, string templatePath, object value, IConfiguration? configuration = null)
            => MiniExcelFacade.SaveAsByTemplate(path, templatePath, value, configuration);

        public static void SaveAsByTemplate(string path, byte[] templateBytes, object value, IConfiguration? configuration = null)
            => MiniExcelFacade.SaveAsByTemplate(path, templateBytes, value, configuration);

        public static void SaveAsByTemplate(Stream stream, string templatePath, object value, IConfiguration? configuration = null)
            => MiniExcelFacade.SaveAsByTemplate(stream, templatePath, value, configuration);

        public static void SaveAsByTemplate(Stream stream, byte[] templateBytes, object value, IConfiguration? configuration = null)
            => MiniExcelFacade.SaveAsByTemplate(stream, templateBytes, value, configuration);

        public static void SaveAsByTemplate(string path, Stream templateStream, object value, IConfiguration? configuration = null)
            => MiniExcelFacade.SaveAsByTemplate(path, templateStream, value, configuration);

        public static void SaveAsByTemplate(Stream stream, Stream templateStream, object value, IConfiguration? configuration = null)
            => MiniExcelFacade.SaveAsByTemplate(stream, templateStream, value, configuration);

        public static Task SaveAsByTemplateAsync(string path, string templatePath, object value, IConfiguration? configuration = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.SaveAsByTemplateAsync(path, templatePath, value, configuration, cancellationToken);

        public static Task SaveAsByTemplateAsync(string path, byte[] templateBytes, object value, IConfiguration? configuration = null)
            => MiniExcelFacade.SaveAsByTemplateAsync(path, templateBytes, value, configuration);

        public static Task SaveAsByTemplateAsync(Stream stream, string templatePath, object value, IConfiguration? configuration = null)
            => MiniExcelFacade.SaveAsByTemplateAsync(stream, templatePath, value, configuration);

        public static Task SaveAsByTemplateAsync(Stream stream, byte[] templateBytes, object value, IConfiguration? configuration = null)
            => MiniExcelFacade.SaveAsByTemplateAsync(stream, templateBytes, value, configuration);

        public static Task SaveAsByTemplateAsync(string path, Stream templateStream, object value, IConfiguration? configuration = null)
            => MiniExcelFacade.SaveAsByTemplateAsync(path, templateStream, value, configuration);

        public static Task SaveAsByTemplateAsync(Stream stream, Stream templateStream, object value, IConfiguration? configuration = null)
            => MiniExcelFacade.SaveAsByTemplateAsync(stream, templateStream, value, configuration);

        public static void MergeSameCells(string mergedFilePath, string path, ExcelType excelType = ExcelType.XLSX, IConfiguration? configuration = null)
            => MiniExcelFacade.MergeSameCells(mergedFilePath, path, excelType, configuration);

        public static void MergeSameCells(Stream stream, string path, ExcelType excelType = ExcelType.XLSX, IConfiguration? configuration = null)
            => MiniExcelFacade.MergeSameCells(stream, path, excelType, configuration);

        public static void MergeSameCells(Stream stream, byte[] file, ExcelType excelType = ExcelType.XLSX, IConfiguration? configuration = null)
            => MiniExcelFacade.MergeSameCells(stream, file, excelType, configuration);

        public static Task MergeSameCellsAsync(string mergedFilePath, string path, ExcelType excelType = ExcelType.XLSX, IConfiguration? configuration = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.MergeSameCellsAsync(mergedFilePath, path, excelType, configuration, cancellationToken);

        public static Task MergeSameCellsAsync(Stream stream, string path, ExcelType excelType = ExcelType.XLSX, IConfiguration? configuration = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.MergeSameCellsAsync(stream, path, excelType, configuration, cancellationToken);

        public static Task MergeSameCellsAsync(Stream stream, byte[] file, ExcelType excelType = ExcelType.XLSX, IConfiguration? configuration = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.MergeSameCellsAsync(stream, file, excelType, configuration, cancellationToken);

        [Obsolete("The use of QueryAsDataTable is not recommended, because it'll load all data into memory.")]
        public static DataTable QueryAsDataTable(string path, bool useHeaderRow = true, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null)
            => MiniExcelFacade.QueryAsDataTable(path, useHeaderRow, sheetName, excelType, startCell, configuration);

        [Obsolete("The use of QueryAsDataTable is not recommended, because it'll load all data into memory.")]
        public static DataTable QueryAsDataTable(Stream stream, bool useHeaderRow = true, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null)
            => MiniExcelFacade.QueryAsDataTable(stream, useHeaderRow, sheetName, excelType, startCell, configuration);

        [Obsolete("The use of QueryAsDataTableAsync is not recommended, because it'll load all data into memory.")]
        public static Task<DataTable> QueryAsDataTableAsync(string path, bool useHeaderRow = true, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.QueryAsDataTableAsync(path, useHeaderRow, sheetName, excelType, startCell, configuration, cancellationToken);

        [Obsolete("The use of QueryAsDataTableAsync is not recommended, because it'll load all data into memory.")]
        public static Task<DataTable> QueryAsDataTableAsync(Stream stream, bool useHeaderRow = true, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.QueryAsDataTableAsync(stream, useHeaderRow, sheetName, excelType, startCell, configuration, cancellationToken);

        public static List<string> GetSheetNames(string path, OpenXmlConfiguration? config = null)
            => MiniExcelFacade.GetSheetNames(path, config);

        public static List<string> GetSheetNames(Stream stream, OpenXmlConfiguration? config = null)
            => MiniExcelFacade.GetSheetNames(stream, config);

        public static Task<List<string>> GetSheetNamesAsync(string path, OpenXmlConfiguration? config = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.GetSheetNamesAsync(path, config, cancellationToken);

        public static Task<List<string>> GetSheetNamesAsync(Stream stream, OpenXmlConfiguration? config = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.GetSheetNamesAsync(stream, config, cancellationToken);

        public static List<SheetInfo> GetSheetInformations(string path, OpenXmlConfiguration? config = null)
            => MiniExcelFacade.GetSheetInformations(path, config);

        public static List<SheetInfo> GetSheetInformations(Stream stream, OpenXmlConfiguration? config = null)
            => MiniExcelFacade.GetSheetInformations(stream, config);

        public static Task<List<SheetInfo>> GetSheetInformationsAsync(string path, OpenXmlConfiguration? config = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.GetSheetInformationsAsync(path, config, cancellationToken);

        public static Task<List<SheetInfo>> GetSheetInformationsAsync(Stream stream, OpenXmlConfiguration? config = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.GetSheetInformationsAsync(stream, config, cancellationToken);

        public static ICollection<string> GetColumns(string path, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null)
            => MiniExcelFacade.GetColumns(path, useHeaderRow, sheetName, excelType, startCell, configuration);

        public static ICollection<string> GetColumns(Stream stream, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null)
            => MiniExcelFacade.GetColumns(stream, useHeaderRow, sheetName, excelType, startCell, configuration);

        public static Task<ICollection<string>> GetColumnsAsync(string path, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.GetColumnsAsync(path, useHeaderRow, sheetName, excelType, startCell, configuration, cancellationToken);

        public static Task<ICollection<string>> GetColumnsAsync(Stream stream, bool useHeaderRow = false, string? sheetName = null, ExcelType excelType = ExcelType.UNKNOWN, string startCell = "A1", IConfiguration? configuration = null, CancellationToken cancellationToken = default)
            => MiniExcelFacade.GetColumnsAsync(stream, useHeaderRow, sheetName, excelType, startCell, configuration, cancellationToken);

        public static IList<ExcelRange> GetSheetDimensions(string path)
            => MiniExcelFacade.GetSheetDimensions(path);

        public static IList<ExcelRange> GetSheetDimensions(Stream stream)
            => MiniExcelFacade.GetSheetDimensions(stream);

        public static Task<IList<ExcelRange>> GetSheetDimensionsAsync(string path, CancellationToken cancellationToken = default)
            => MiniExcelFacade.GetSheetDimensionsAsync(path, cancellationToken);

        public static Task<IList<ExcelRange>> GetSheetDimensionsAsync(Stream stream, CancellationToken cancellationToken = default)
            => MiniExcelFacade.GetSheetDimensionsAsync(stream, cancellationToken);

        public static void ConvertCsvToXlsx(string csv, string xlsx)
            => MiniExcelFacade.ConvertCsvToXlsx(csv, xlsx);

        public static void ConvertCsvToXlsx(Stream csv, Stream xlsx)
            => MiniExcelFacade.ConvertCsvToXlsx(csv, xlsx);

        public static Task ConvertCsvToXlsxAsync(string csv, string xlsx, CancellationToken cancellationToken = default)
            => MiniExcelFacade.ConvertCsvToXlsxAsync(csv, xlsx, cancellationToken);

        public static Task ConvertCsvToXlsxAsync(Stream csv, Stream xlsx, CancellationToken cancellationToken = default)
            => MiniExcelFacade.ConvertCsvToXlsxAsync(csv, xlsx, cancellationToken);

        public static void ConvertXlsxToCsv(string xlsx, string csv)
            => MiniExcelFacade.ConvertXlsxToCsv(xlsx, csv);

        public static void ConvertXlsxToCsv(Stream xlsx, Stream csv)
            => MiniExcelFacade.ConvertXlsxToCsv(xlsx, csv);

        public static Task ConvertXlsxToCsvAsync(string xlsx, string csv, CancellationToken cancellationToken = default)
            => MiniExcelFacade.ConvertXlsxToCsvAsync(xlsx, csv, cancellationToken);

        public static Task ConvertXlsxToCsvAsync(Stream xlsx, Stream csv, CancellationToken cancellationToken = default)
            => MiniExcelFacade.ConvertXlsxToCsvAsync(xlsx, csv, cancellationToken);
    }
}
#pragma warning restore CS0618
