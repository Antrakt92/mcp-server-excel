using System.Globalization;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands.Workbook;

public partial class WorkbookCommands
{
    /// <inheritdoc />
    public PrintAreaExportResult ExportPrintAreas(IExcelBatch batch, string? sheetName, string targetPath,
        string? areaIndices = null, List<string>? sheetNames = null)
    {
        if ((sheetName is null) == (sheetNames is null))
            throw new ArgumentException("Specify exactly one worksheet name or ordered list of worksheet names.");
        if (sheetNames is not null && areaIndices is not null)
            throw new ArgumentException("Print area indices can only be used with a single worksheet name.", nameof(areaIndices));
        if (sheetNames is { Count: < 1 or > 32 })
            throw new ArgumentException("Specify 1 to 32 worksheet names.", nameof(sheetNames));
        string[] names = sheetNames is null ? [sheetName!] : [.. sheetNames];
        if (names.Any(string.IsNullOrWhiteSpace) || names.Distinct(StringComparer.OrdinalIgnoreCase).Count() != names.Length)
            throw new ArgumentException("Specify unique, nonblank worksheet names.");

        var output = ValidateOutputPath(targetPath, false);
        if (!string.Equals(Path.GetExtension(output), ".pdf", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Expected a PDF output path.", nameof(targetPath));

        return batch.Execute((ctx, token) =>
        {
            if (!ctx.IsReadOnlyPrintSession || !ctx.Book.ReadOnly || ctx.App.Visible)
                throw new InvalidOperationException("Open a single workbook hidden and read-only with macros disabled before exporting print areas.");

            var stage = CreateOutputStagingPath(output);
            var sheets = new PrintAreaSheetResult[names.Length];
            Exception? failure = null;
            try
            {
                if (names.Length == 1)
                    sheets[0] = ExportSheetAreas(ctx.Book, names[0], areaIndices, stage, token);
                else
                    ExportOrderedSheets(ctx.Book, names, sheets, stage, token);

                token.ThrowIfCancellationRequested();
                PublishStagedOutput(stage, output, false);
                return new PrintAreaExportResult
                {
                    Success = true,
                    Action = "export-print-areas",
                    FilePath = output,
                    AreaIndices = sheetNames is null ? sheets[0].AreaIndices : [],
                    PageCount = sheets.Sum(sheet => sheet.PageCount),
                    Sheets = sheets
                };
            }
            catch (Exception ex)
            {
                failure = ex;
                throw;
            }
            finally
            {
                OperationCleanup.Run(() => File.Delete(stage), failure);
            }
        });
    }

    private static void ExportOrderedSheets(Excel.Workbook book, string[] names, PrintAreaSheetResult[] sheets,
        string stage, CancellationToken token)
    {
        // Excel exports grouped tabs in workbook order. Render independently to avoid changing selection or tab order.
        var parts = new List<string>();
        Exception? failure = null;
        try
        {
            for (int i = 0; i < names.Length; i++)
            {
                token.ThrowIfCancellationRequested();
                string part = CreateOutputStagingPath(stage);
                parts.Add(part);
                sheets[i] = ExportSheetAreas(book, names[i], null, part, token);
            }

            token.ThrowIfCancellationRequested();
            using (var stream = new FileStream(stage, FileMode.CreateNew, FileAccess.ReadWrite))
                UglyToad.PdfPig.Writer.PdfMerger.Merge(stream, parts.ToArray());
            using var document = UglyToad.PdfPig.PdfDocument.Open(stage);
            if (document.NumberOfPages != sheets.Sum(sheet => sheet.PageCount))
                throw new InvalidDataException("Merged PDF page count differs from the exported worksheets.");
        }
        catch (Exception ex)
        {
            failure = ex;
            throw;
        }
        finally
        {
            OperationCleanup.Run(() => DeleteParts(parts), failure);
        }
    }

    private static void DeleteParts(List<string> parts)
    {
        var errors = new List<Exception>();
        foreach (string part in parts)
        {
            try { File.Delete(part); }
            catch (IOException ex) { errors.Add(ex); }
            catch (UnauthorizedAccessException ex) { errors.Add(ex); }
        }
        if (errors.Count != 0)
            throw new AggregateException("Unable to remove temporary worksheet PDFs.", errors);
    }

    private static PrintAreaSheetResult ExportSheetAreas(Excel.Workbook book, string sheetName,
        string? areaIndices, string stage, CancellationToken token)
    {
        Excel.Worksheet? sheet = null;
        Excel.PageSetup? setup = null;
        Excel.Range? configured = null;
        Excel.Areas? areas = null;
        Excel.Range? selected = null;
        try
        {
            sheet = ComUtilities.FindSheet(book, sheetName);
            if (sheet is null || sheet.Visible != Excel.XlSheetVisibility.xlSheetVisible)
                throw new ArgumentException("Select an existing visible worksheet.", nameof(sheetName));
            setup = sheet.PageSetup;
            string address = setup.PrintArea;
            if (string.IsNullOrWhiteSpace(address))
                throw new InvalidOperationException("The selected worksheet has no configured print area.");
            configured = sheet.Range[address];
            areas = configured.Areas;
            var indices = SelectPrintAreas(areaIndices, areas.Count);
            var addresses = new List<string>();
            foreach (var index in indices)
            {
                Excel.Range? area = null;
                try
                {
                    area = areas[index];
                    addresses.Add(area.Address);
                }
                finally { ComUtilities.Release(ref area); }
            }

            selected = sheet.Range[string.Join(",", addresses)];
            token.ThrowIfCancellationRequested();
            selected.ExportAsFixedFormat(Excel.XlFixedFormatType.xlTypePDF, stage,
                Excel.XlFixedFormatQuality.xlQualityStandard, false, true, OpenAfterPublish: false);
            int pageCount;
            using (var document = UglyToad.PdfPig.PdfDocument.Open(stage))
                pageCount = document.NumberOfPages;
            if (pageCount < 1)
                throw new InvalidDataException("Excel produced an empty PDF.");
            return new PrintAreaSheetResult(sheetName, indices, pageCount);
        }
        finally
        {
            ComUtilities.Release(ref selected);
            ComUtilities.Release(ref areas);
            ComUtilities.Release(ref configured);
            ComUtilities.Release(ref setup);
            ComUtilities.Release(ref sheet);
        }
    }

    private static int[] SelectPrintAreas(string? selection, int count)
    {
        if (count is < 1 or > 256)
            throw new InvalidOperationException("Expected between 1 and 256 configured print areas.");
        if (selection is null)
            return Enumerable.Range(1, count).ToArray();
        if (selection.Length > 2048)
            throw new ArgumentException("Print area selection is too long.", nameof(selection));
        var indices = new SortedSet<int>();
        foreach (var part in selection.Split(',', StringSplitOptions.TrimEntries))
        {
            if (!int.TryParse(part, NumberStyles.None, CultureInfo.InvariantCulture, out int index)
                || index < 1 || index > count || !indices.Add(index))
                throw new ArgumentException($"Specify unique print area numbers from 1 to {count}.", nameof(selection));
        }
        return [.. indices];
    }
}
