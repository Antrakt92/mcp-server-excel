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
    public PrintAreaExportResult ExportPrintAreas(IExcelBatch batch, string sheetName, string targetPath, string? areaIndices = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        var output = ValidateOutputPath(targetPath, false);
        if (!string.Equals(Path.GetExtension(output), ".pdf", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Expected a PDF output path.", nameof(targetPath));

        var stage = CreateOutputStagingPath(output);
        return batch.Execute((ctx, token) =>
        {
            if (!ctx.IsReadOnlyPrintSession || !ctx.Book.ReadOnly || ctx.App.Visible)
                throw new InvalidOperationException("Open a single workbook hidden and read-only with macros disabled before exporting print areas.");

            Excel.Worksheet? sheet = null;
            Excel.PageSetup? setup = null;
            Excel.Range? configured = null;
            Excel.Areas? areas = null;
            Excel.Range? selected = null;
            Exception? failure = null;
            try
            {
                sheet = ComUtilities.FindSheet(ctx.Book, sheetName);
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
                token.ThrowIfCancellationRequested();
                PublishStagedOutput(stage, output, false);
                return new PrintAreaExportResult
                {
                    Success = true,
                    Action = "export-print-areas",
                    FilePath = output,
                    AreaIndices = indices,
                    PageCount = pageCount
                };
            }
            catch (Exception ex)
            {
                failure = ex;
                throw;
            }
            finally
            {
                ComUtilities.Release(ref selected);
                ComUtilities.Release(ref areas);
                ComUtilities.Release(ref configured);
                ComUtilities.Release(ref setup);
                ComUtilities.Release(ref sheet);
                OperationCleanup.Run(() => File.Delete(stage), failure);
            }
        });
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
