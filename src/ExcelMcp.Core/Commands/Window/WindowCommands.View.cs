using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands.Window;

/// <summary>
/// Worksheet-specific workbook window view operations.
/// </summary>
public partial class WindowCommands
{
    private const int MaxSplitRows = 1_048_575;
    private const int MaxSplitColumns = 16_383;

    /// <inheritdoc />
    public WorksheetViewResult GetView(IExcelBatch batch, string sheetName)
    {
        return batch.Execute((ctx, ct) =>
        {
            Excel.Worksheet? sheet = null;
            try
            {
                sheet = WorksheetLookup.Require(ctx.Book, sheetName);
                using var view = WorksheetViewTarget.Bind(ctx, sheet, sheetName);
                view.Activate();
                var window = view.Window;

                return ReadWorksheetView(batch, "get-view", sheetName, window, sheet);
            }
            finally
            {
                ComUtilities.Release(ref sheet);
            }
        });
    }

    /// <inheritdoc />
    public WorksheetViewResult SetView(IExcelBatch batch, string sheetName, string? topLeftCell = null, string? select = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        if (topLeftCell is null && select is null)
            throw new ArgumentException("Provide at least one of topLeftCell or select.");
        if (topLeftCell is not null)
            ValidateViewAddress(topLeftCell, nameof(topLeftCell));
        if (select is not null)
            ValidateViewAddress(select, nameof(select));

        return batch.Execute((ctx, ct) =>
        {
            Excel.Worksheet? sheet = null;
            Excel.Range? origin = null;
            Excel.Range? selection = null;
            WorksheetViewTarget? view = null;
            Excel.Panes? panes = null;
            Excel.Pane? pane = null;
            try
            {
                sheet = WorksheetLookup.Require(ctx.Book, sheetName);
                if (topLeftCell is not null)
                {
                    origin = sheet.Range[topLeftCell];
                    ValidateViewRange(ctx.Book, sheet, origin, nameof(topLeftCell), singleCell: true);
                }
                if (select is not null)
                {
                    selection = sheet.Range[select];
                    ValidateViewRange(ctx.Book, sheet, selection, nameof(select), singleCell: false);
                }

                ct.ThrowIfCancellationRequested();
                view = WorksheetViewTarget.Bind(ctx, sheet, sheetName);
                view.Activate();
                var window = view.Window;
                if (selection is not null)
                {
                    selection.Select();
                    view.EnsureActive();
                }
                if (origin is not null)
                {
                    panes = window.Panes;
                    pane = panes[panes.Count];
                    pane.ScrollRow = origin.Row;
                    pane.ScrollColumn = origin.Column;
                }
                return ReadWorksheetView(batch, "set-view", sheetName, window, sheet);
            }
            finally
            {
                ComUtilities.Release(ref pane);
                ComUtilities.Release(ref panes);
                view?.Dispose();
                ComUtilities.Release(ref selection);
                ComUtilities.Release(ref origin);
                ComUtilities.Release(ref sheet);
            }
        });
    }

    private static void ValidateViewAddress(string address, string parameterName)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(address, parameterName);
        if (address.IndexOfAny(['!', '[', ']']) >= 0)
            throw new ArgumentException("Use an address on the named worksheet, without a sheet or workbook qualifier.", parameterName);
    }

    private static void ValidateViewRange(
        Excel.Workbook workbook, Excel.Worksheet sheet, Excel.Range range, string parameterName, bool singleCell)
    {
        Excel.Areas? areas = null;
        Excel.Worksheet? rangeSheet = null;
        Excel.Workbook? rangeBook = null;
        try
        {
            areas = range.Areas;
            if (areas.Count != 1)
                throw new ArgumentException("Use one continuous range on the named worksheet.", parameterName);
            if (singleCell && Convert.ToInt64((object)range.CountLarge, System.Globalization.CultureInfo.InvariantCulture) != 1)
                throw new ArgumentException("The top-left position must identify exactly one cell.", parameterName);
            rangeSheet = range.Worksheet;
            rangeBook = (Excel.Workbook)rangeSheet.Parent;
            if (!string.Equals(rangeSheet.Name, sheet.Name, StringComparison.OrdinalIgnoreCase)
                || !string.Equals(rangeBook.FullName, workbook.FullName, StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("The range must belong to the named worksheet in this workbook.", parameterName);
        }
        finally
        {
            ComUtilities.Release(ref rangeBook);
            ComUtilities.Release(ref rangeSheet);
            ComUtilities.Release(ref areas);
        }
    }

    private static WorksheetViewResult ReadWorksheetView(
        IExcelBatch batch, string action, string sheetName, Excel.Window window, Excel.Worksheet sheet)
    {
        Excel.Panes? panes = null;
        Excel.Pane? pane = null;
        Excel.Range? cells = null;
        Excel.Range? origin = null;
        object? selection = null;
        Excel.Range? activeCell = null;
        Excel.Chart? chart = null;
        try
        {
            panes = window.Panes;
            pane = panes[panes.Count];
            cells = sheet.Cells;
            origin = (Excel.Range)cells[pane.ScrollRow, pane.ScrollColumn];
            var result = new WorksheetViewResult
            {
                Action = action,
                FilePath = batch.WorkbookPath,
                SheetName = sheetName,
                TopLeftCell = origin.Address,
                FreezePanes = window.FreezePanes,
                SplitRow = window.SplitRow,
                SplitColumn = window.SplitColumn,
                Zoom = Convert.ToInt32((object)window.Zoom, System.Globalization.CultureInfo.InvariantCulture),
                DisplayGridlines = window.DisplayGridlines,
                DisplayHeadings = window.DisplayHeadings,
                DisplayOutlineSymbols = window.DisplayOutline,
                DisplayFormulas = window.DisplayFormulas
            };
            selection = window.Selection;
            if (selection is Excel.Range range)
            {
                result.SelectionKind = "range";
                result.SelectedRangeAddress = range.Address;
                activeCell = window.ActiveCell;
                result.ActiveCellAddress = activeCell.Address;
            }
            else
            {
                chart = window.ActiveChart;
                result.SelectionKind = chart is not null ? "chart"
                    : selection is Excel.ShapeRange ? "shapes" : "unsupported";
            }
            result.Success = true;
            return result;
        }
        finally
        {
            ComUtilities.Release(ref chart);
            ComUtilities.Release(ref activeCell);
            ComUtilities.Release(ref selection);
            ComUtilities.Release(ref origin);
            ComUtilities.Release(ref cells);
            ComUtilities.Release(ref pane);
            ComUtilities.Release(ref panes);
        }
    }

    /// <inheritdoc />
    public OperationResult FreezePanes(IExcelBatch batch, string sheetName, int frozenRows = 0, int frozenColumns = 0)
    {
        ValidatePaneCounts(frozenRows, frozenColumns, requireBoundary: true);

        return UpdateView(batch, sheetName, "freeze-panes", window =>
        {
            if (window.View == Excel.XlWindowView.xlPageLayoutView)
            {
                throw new InvalidOperationException(
                    $"Cannot freeze panes on worksheet '{sheetName}' in Page Layout view. " +
                    "Switch the worksheet to Normal view in Excel, then retry. " +
                    "Pane settings and selection were not changed.");
            }

            window.FreezePanes = false;
            if (frozenRows > 0)
                window.ScrollRow = 1;
            if (frozenColumns > 0)
                window.ScrollColumn = 1;
            window.SplitRow = frozenRows;
            window.SplitColumn = frozenColumns;
            window.FreezePanes = true;

            var actualFrozen = window.FreezePanes;
            var actualRows = window.SplitRow;
            var actualColumns = window.SplitColumn;
            if (!actualFrozen || actualRows != frozenRows || actualColumns != frozenColumns)
            {
                throw new InvalidOperationException(
                    $"Excel did not apply the requested frozen panes on worksheet '{sheetName}'. " +
                    $"Requested rows={frozenRows}, columns={frozenColumns}; " +
                    $"actual freezePanes={actualFrozen}, splitRow={actualRows}, splitColumn={actualColumns}. " +
                    "Changes were not rolled back. Inspect the worksheet with window get-view before retrying.");
            }
        });
    }

    /// <inheritdoc />
    public OperationResult UnfreezePanes(IExcelBatch batch, string sheetName)
    {
        return UpdateView(batch, sheetName, "unfreeze-panes", window =>
        {
            window.FreezePanes = false;
            window.SplitRow = 0;
            window.SplitColumn = 0;
        });
    }

    /// <inheritdoc />
    public OperationResult SetSplit(IExcelBatch batch, string sheetName, int splitRows = 0, int splitColumns = 0)
    {
        ValidatePaneCounts(splitRows, splitColumns, requireBoundary: false);

        return UpdateView(batch, sheetName, "set-split", window =>
        {
            window.FreezePanes = false;
            window.SplitRow = splitRows;
            window.SplitColumn = splitColumns;
        });
    }

    /// <inheritdoc />
    public OperationResult SetZoom(IExcelBatch batch, string sheetName, int zoom)
    {
        if (zoom is < 10 or > 400)
        {
            throw new ArgumentOutOfRangeException(nameof(zoom), zoom, "Zoom must be between 10 and 400 percent.");
        }

        return UpdateView(batch, sheetName, "set-zoom", window => window.Zoom = zoom);
    }

    /// <inheritdoc />
    public OperationResult SetDisplayOptions(
        IExcelBatch batch,
        string sheetName,
        bool? showGridlines = null,
        bool? showHeadings = null,
        bool? showOutlineSymbols = null,
        bool? showFormulas = null)
    {
        if (!showGridlines.HasValue
            && !showHeadings.HasValue
            && !showOutlineSymbols.HasValue
            && !showFormulas.HasValue)
        {
            throw new ArgumentException("Provide at least one display option to change.");
        }

        return UpdateView(batch, sheetName, "set-display-options", window =>
        {
            if (showGridlines.HasValue)
            {
                window.DisplayGridlines = showGridlines.Value;
            }

            if (showHeadings.HasValue)
            {
                window.DisplayHeadings = showHeadings.Value;
            }

            if (showOutlineSymbols.HasValue)
            {
                window.DisplayOutline = showOutlineSymbols.Value;
            }

            if (showFormulas.HasValue)
            {
                window.DisplayFormulas = showFormulas.Value;
            }
        });
    }

    private static void ValidatePaneCounts(int rows, int columns, bool requireBoundary)
    {
        if (rows < 0)
        {
            throw new ArgumentOutOfRangeException(nameof(rows), rows, "Row count cannot be negative.");
        }

        if (rows > MaxSplitRows)
        {
            throw new ArgumentOutOfRangeException(
                nameof(rows),
                rows,
                $"Row count cannot exceed {MaxSplitRows}.");
        }

        if (columns < 0)
        {
            throw new ArgumentOutOfRangeException(nameof(columns), columns, "Column count cannot be negative.");
        }

        if (columns > MaxSplitColumns)
        {
            throw new ArgumentOutOfRangeException(
                nameof(columns),
                columns,
                $"Column count cannot exceed {MaxSplitColumns}.");
        }

        if (requireBoundary && rows == 0 && columns == 0)
        {
            throw new ArgumentException("At least one frozen row or frozen column is required.");
        }
    }

    private static OperationResult UpdateView(
        IExcelBatch batch, string sheetName, string action, Action<Excel.Window> update)
    {
        return batch.Execute((ctx, ct) =>
        {
            Excel.Worksheet? sheet = null;
            try
            {
                sheet = WorksheetLookup.Require(ctx.Book, sheetName);
                using var view = WorksheetViewTarget.Bind(ctx, sheet, sheetName);
                ct.ThrowIfCancellationRequested();
                view.Activate();
                update(view.Window);
                view.EnsureActive();
                return new OperationResult
                {
                    Success = true,
                    Action = action,
                    FilePath = batch.WorkbookPath,
                    Message = $"Worksheet view updated for '{sheetName}'."
                };
            }
            finally
            {
                ComUtilities.Release(ref sheet);
            }
        });
    }
}
