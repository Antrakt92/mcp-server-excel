using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.Runtime.InteropServices;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace Sbroenne.ExcelMcp.Core.Commands.Screenshot;

/// <summary>
/// Implementation of screenshot commands.
///
/// Captures the real Excel window with the Win32 <c>PrintWindow</c> API and crops to the requested
/// range. Capture uses no clipboard and writes no cells. Excel can run workbook events
/// while the requested view is activated or restored.
/// </summary>
public partial class ScreenshotCommands : IScreenshotCommands
{
    // Excel WindowState constants
    private const Excel.XlWindowState XlNormal = Excel.XlWindowState.xlNormal;
    private const Excel.XlWindowState XlMinimized = Excel.XlWindowState.xlMinimized;

    // Excel needs a moment to render after the window becomes visible or the view changes.
    private const int VisibilitySettleMs = 600;
    private const int WindowStateSettleMs = 300;
    private const int ViewSettleMs = 300;

    /// <summary>
    /// Captures a specific range as an image.
    /// </summary>
    public ScreenshotResult CaptureRange(IExcelBatch batch, string? sheetName = null, string rangeAddress = "A1:Z30", ScreenshotQuality quality = ScreenshotQuality.Medium)
    {
        return batch.Execute((ctx, ct) =>
        {
            Excel.Worksheet? sheet = null;
            Excel.Range? range = null;
            Excel.Areas? areas = null;
            try
            {
                sheet = Utilities.WorksheetLookup.Get(ctx.Book,
                    string.IsNullOrWhiteSpace(sheetName) ? null : sheetName);

                range = sheet.Range[rangeAddress];
                areas = range.Areas;
                if (areas.Count != 1)
                    throw new ArgumentException("Screenshot capture requires one rectangular range. Capture disjoint areas separately.", nameof(rangeAddress));

                string actualSheet = sheet.Name?.ToString() ?? "Sheet1";
                string actualRange = range.Address?.ToString() ?? rangeAddress;

                return ExportRangeAsImage(ctx, sheet, range, actualSheet, actualRange, quality, ct);
            }
            finally
            {
                ComUtilities.Release(ref areas);
                ComUtilities.Release(ref range);
                ComUtilities.Release(ref sheet);
            }
        });
    }

    /// <summary>
    /// Captures the entire used area of a worksheet and its embedded charts as an image.
    /// Large sheets are tiled and may be truncated by the capture tile limit, which is reported in
    /// the result message.
    /// </summary>
    public ScreenshotResult CaptureSheet(IExcelBatch batch, string? sheetName = null, ScreenshotQuality quality = ScreenshotQuality.Medium)
    {
        return batch.Execute((ctx, ct) =>
        {
            Excel.Worksheet? sheet = null;
            Excel.Range? usedRange = null;
            Excel.Range? captureRange = null;
            try
            {
                sheet = Utilities.WorksheetLookup.Get(ctx.Book,
                    string.IsNullOrWhiteSpace(sheetName) ? null : sheetName);

                usedRange = sheet.UsedRange;
                string actualSheet = sheet.Name?.ToString() ?? "Sheet1";

                captureRange = GetCaptureRangeIncludingCharts(sheet, usedRange, ct);

                string actualRange = captureRange.Address?.ToString() ?? "A1";

                return ExportRangeAsImage(ctx, sheet, captureRange, actualSheet, actualRange, quality, ct);
            }
            finally
            {
                ComUtilities.Release(ref captureRange);
                ComUtilities.Release(ref usedRange);
                ComUtilities.Release(ref sheet);
            }
        });
    }

    /// <summary>
    /// Gets the smallest cell range containing the used cells and all embedded chart shapes.
    /// Chart objects do not expand Excel's UsedRange, but their anchor cells describe the area that
    /// must be visible for a window screenshot to include them.
    /// </summary>
    private static Excel.Range GetCaptureRangeIncludingCharts(Excel.Worksheet sheet, Excel.Range usedRange, CancellationToken ct)
    {
        Excel.Range? usedRows = null;
        Excel.Range? usedColumns = null;
        Excel.Shapes? shapes = null;
        Excel.Shape? shape = null;
        Excel.Range? topLeftCell = null;
        Excel.Range? bottomRightCell = null;

        try
        {
            int firstRow = Convert.ToInt32(usedRange.Row);
            int firstColumn = Convert.ToInt32(usedRange.Column);
            usedRows = usedRange.Rows;
            usedColumns = usedRange.Columns;
            int lastRow = firstRow + Convert.ToInt32(usedRows.Count) - 1;
            int lastColumn = firstColumn + Convert.ToInt32(usedColumns.Count) - 1;

            shapes = sheet.Shapes;
            int shapeCount = Convert.ToInt32(shapes.Count);

            for (int index = 1; index <= shapeCount; index++)
            {
                ct.ThrowIfCancellationRequested();

                try
                {
                    shape = shapes.Item(index);

                    // msoChart
                    if (shape.Type != Office.MsoShapeType.msoChart)
                    {
                        continue;
                    }

                    // msoFalse: hidden charts are not rendered, so they must not expand the capture area
                    if (shape.Visible == Office.MsoTriState.msoFalse)
                    {
                        continue;
                    }

                    topLeftCell = shape.TopLeftCell;
                    bottomRightCell = shape.BottomRightCell;

                    firstRow = Math.Min(firstRow, Convert.ToInt32(topLeftCell.Row));
                    firstColumn = Math.Min(firstColumn, Convert.ToInt32(topLeftCell.Column));
                    lastRow = Math.Max(lastRow, Convert.ToInt32(bottomRightCell.Row));
                    lastColumn = Math.Max(lastColumn, Convert.ToInt32(bottomRightCell.Column));
                }
                finally
                {
                    ComUtilities.Release(ref bottomRightCell);
                    ComUtilities.Release(ref topLeftCell);
                    ComUtilities.Release(ref shape);
                }
            }

            return GetRange(sheet, firstRow, firstColumn, lastRow, lastColumn);
        }
        finally
        {
            ComUtilities.Release(ref shapes);
            ComUtilities.Release(ref usedColumns);
            ComUtilities.Release(ref usedRows);
        }
    }

    /// <summary>Gets a worksheet range by its inclusive cell boundaries.</summary>
    private static Excel.Range GetRange(Excel.Worksheet sheet, int firstRow, int firstColumn, int lastRow, int lastColumn)
    {
        Excel.Range? cells = null;
        Excel.Range? topLeft = null;
        Excel.Range? bottomRight = null;

        try
        {
            cells = sheet.Cells;
            topLeft = (Excel.Range)cells[firstRow, firstColumn];
            bottomRight = (Excel.Range)cells[lastRow, lastColumn];

            return sheet.Range[topLeft, bottomRight];
        }
        finally
        {
            ComUtilities.Release(ref bottomRight);
            ComUtilities.Release(ref topLeft);
            ComUtilities.Release(ref cells);
        }
    }

    /// <summary>
    /// Captures a range by photographing the Excel window and cropping to the range rectangle.
    ///
    /// The window must be visible for Windows to render it, so a hidden or minimized Excel is
    /// temporarily shown. Zoom and scroll position are adjusted to bring the range into view and
    /// are restored afterwards.
    /// </summary>
    private static ScreenshotResult ExportRangeAsImage(ExcelContext context, Excel.Worksheet sheet,
        Excel.Range range, string sheetName, string rangeAddress, ScreenshotQuality quality, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        WorksheetViewTarget.RequireVisible(sheet, sheetName);
        return DpiAwareness.Execute<ScreenshotResult>(() =>
            CaptureRangeImage(context, sheet, range, sheetName, rangeAddress, quality, cancellationToken));
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "Retains a capture failure until every view restoration has run, then rethrows it or all restoration failures; no failed capture is returned as success.")]
    private static ScreenshotResult CaptureRangeImage(ExcelContext context, Excel.Worksheet sheet,
        Excel.Range range, string sheetName, string rangeAddress, ScreenshotQuality quality, CancellationToken cancellationToken)
    {
        var app = context.App;
        WorksheetViewTarget? view = null;
        Excel.Window? previousWindow = null;
        object? previousSheet = null;
        object? originalTargetSheet = null;
        Bitmap? composed = null;

        bool visibilityChanged = false;
        bool screenUpdatingChanged = false;
        Excel.XlWindowState? originalWindowState = null;
        bool windowStateChanged = false;
        int originalZoom = 100;
        bool zoomChanged = false;
        ScreenshotPaneState? paneState = null;
        Exception? captureFailure = null;
        var restoreFailures = new List<Exception>();
        ScreenshotResult? result = null;

        try
        {
            cancellationToken.ThrowIfCancellationRequested();
            bool wasVisible = (bool)app.Visible;
            if (!wasVisible)
            {
                app.Visible = true;
                visibilityChanged = true;
                Thread.Sleep(VisibilitySettleMs);
            }

            // Batch execution suppresses ScreenUpdating for speed, which leaves Excel showing its
            // last painted frame. A screenshot is the one operation that needs Excel to actually
            // redraw, so turn painting back on for the duration of the capture.
            if (!(bool)app.ScreenUpdating)
            {
                app.ScreenUpdating = true;
                screenUpdatingChanged = true;
            }

            previousWindow = app.ActiveWindow
                ?? throw new InvalidOperationException("Excel has no active window to capture.");
            previousSheet = previousWindow.ActiveSheet;

            // The initially active window can belong to another workbook. Only
            // restore and later minimize the window bound to the requested sheet.
            view = WorksheetViewTarget.Bind(context, sheet, sheetName);
            var window = view.Window;
            // Another workbook or another window of this workbook can have focus.
            // Keep the sheet of the capture window as well as that of the active window.
            if (previousWindow.Hwnd != window.Hwnd)
                originalTargetSheet = window.ActiveSheet;
            originalWindowState = window.WindowState;
            if (originalWindowState == XlMinimized)
            {
                window.WindowState = XlNormal;
                windowStateChanged = true;
                Thread.Sleep(WindowStateSettleMs);
            }

            view.Activate();
            if (view.Handle == IntPtr.Zero)
                throw new InvalidOperationException("Excel did not report a window handle. Make the Excel window visible and retry the screenshot.");

            SetForegroundWindow(view.Handle);
            Thread.Sleep(ViewSettleMs);
            view.EnsureActive();

            originalZoom = Convert.ToInt32((object)window.Zoom, CultureInfo.InvariantCulture);
            // Recreating a freeze marks the workbook modified even after exact restoration.
            paneState = ScreenshotPaneState.Capture(window);

            // Changing zoom can shift an unfrozen split even when the original zoom is
            // restored. Tile the existing panes at their original scale instead.
            cancellationToken.ThrowIfCancellationRequested();
            CapturePlanner.CapturePlan plan = paneState.HasMultiplePanes
                ? CapturePlanner.Replan(range, originalZoom, CapturePlanner.MeasureUsablePane(window), cancellationToken)
                : CapturePlanner.Plan(window, range, cancellationToken);

            if (plan.Zoom != originalZoom)
            {
                window.Zoom = plan.Zoom;
                zoomChanged = true;
                Thread.Sleep(ViewSettleMs);
            }

            view.EnsureActive();
            composed = paneState.HasMultiplePanes
                ? CapturePaneTiles(view, range, ref plan, cancellationToken)
                : CaptureTiles(view, range, ref plan, cancellationToken);
            view.EnsureActive();

            cancellationToken.ThrowIfCancellationRequested();
            var encoded = ScreenshotEncoder.Encode(composed, quality);
            cancellationToken.ThrowIfCancellationRequested();

            string message = $"Captured {rangeAddress} on '{sheetName}' ({encoded.Width}x{encoded.Height}px)";

            if (plan.CapturedTiles > 1)
            {
                message += $" from {plan.CapturedTiles} tiles at {plan.Zoom}% zoom";
            }

            if (plan.Truncated)
            {
                message += ". The range was too large to capture in full and was truncated to its top-left portion - capture a smaller range for complete output";
            }

            result = new ScreenshotResult
            {
                Success = true,
                ImageBase64 = Convert.ToBase64String(encoded.Data),
                MimeType = encoded.MimeType,
                Width = encoded.Width,
                Height = encoded.Height,
                SheetName = sheetName,
                RangeAddress = rangeAddress,
                Message = message
            };
        }
        catch (Exception exception)
        {
            captureFailure = exception;
        }
        finally
        {
            [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
                Justification = "Collects every view-restoration failure so later restoration still runs; all collected failures are thrown below, together with any capture failure.")]
            void Restore(Action action)
            {
                try { action(); }
                catch (Exception exception) { restoreFailures.Add(exception); }
            }

            // Reading the initial view can fail while a different window still
            // has focus. No activation or window change has been attempted yet.
            if (view is not null && originalWindowState is { } savedWindowState)
            {
                var window = view.Window;
                // A redirected view must never receive this sheet's zoom or scroll positions.
                void RestoreView(Action action) => Restore(() =>
                {
                    view.EnsureActive();
                    action();
                });

                // Zoom first: Excel scrolls to keep the selection visible when zoom changes, so
                // restoring the scroll position afterwards is what actually sticks.
                if (zoomChanged)
                {
                    RestoreView(() => window.Zoom = originalZoom);
                }

                if (paneState is not null)
                {
                    RestoreView(() => paneState.Restore(window));
                }

                void RestoreSheet(Excel.Window owner, object original) => Restore(() =>
                {
                    // A sheet activation may have failed inside the bound window.
                    // Restore focus only from that window. Events can still redirect each step.
                    view.EnsureActive(checkSheet: false);
                    RestoreActiveSheet(app, owner, original);
                });

                if (originalTargetSheet is not null)
                    RestoreSheet(window, originalTargetSheet);
                if (previousWindow is not null && previousSheet is not null)
                    RestoreSheet(previousWindow, previousSheet);

                if (windowStateChanged)
                    Restore(() => window.WindowState = savedWindowState);

                // A WindowActivate event on the previous workbook can change the
                // capture window's tab and return focus before Excel reports success.
                if (originalTargetSheet is not null)
                    Restore(() => VerifyRestoredSheet(window, originalTargetSheet));
                if (windowStateChanged && previousWindow is not null && previousSheet is not null)
                    Restore(() => VerifyActiveView(app, previousWindow, previousSheet));
            }

            if (screenUpdatingChanged)
            {
                Restore(() => app.ScreenUpdating = false);
            }

            if (visibilityChanged)
            {
                Restore(() => app.Visible = false);
            }

            composed?.Dispose();
            ComUtilities.Release(ref originalTargetSheet);
            view?.Dispose();
            ComUtilities.Release(ref previousSheet);
            ComUtilities.Release(ref previousWindow);
        }
        if (restoreFailures.Count > 0)
        {
            if (captureFailure is not null)
                restoreFailures.Insert(0, captureFailure);
            var failure = new AggregateException("Screenshot view restoration failed.", restoreFailures);
            if (captureFailure is OperationCanceledException canceled)
                throw new OperationCanceledException(failure.Message, failure, canceled.CancellationToken);
            throw failure;
        }
        if (captureFailure is not null)
            System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(captureFailure).Throw();
        return result ?? throw new InvalidOperationException("Screenshot capture produced no image.");
    }

    /// <summary>
    /// Captures each planned tile and stitches them into a single bitmap.
    /// </summary>
    private static Bitmap CaptureTiles(WorksheetViewTarget view,
        Excel.Range range, ref CapturePlanner.CapturePlan plan, CancellationToken cancellationToken)
    {
        var window = view.Window;
        var hwnd = view.Handle;
        int dpi = WindowCapture.GetWindowDpi(hwnd);
        double deviceScale = dpi / 72.0;
        double pixelsPerPoint = deviceScale * plan.Zoom / 100.0;

        PaneOrigin paneOrigin = MeasurePaneOrigin(window);

        // Measured after the capture zoom is applied and at the settled A1 scroll position, so that
        // the planned tile size and the capturable tile size agree exactly.
        CapturePlanner.UsablePane usable = CapturePlanner.MeasureUsablePane(window);
        int paneMaxWidth = (int)Math.Round(usable.Width * deviceScale);
        int paneMaxHeight = (int)Math.Round(usable.Height * deviceScale);

        plan = CapturePlanner.ReplanPixels(range, plan.Zoom, usable, pixelsPerPoint,
            paneMaxWidth, paneMaxHeight, cancellationToken);

        int[] columnOffsets = BuildPixelOffsets(range, false, plan.ColumnSegments, pixelsPerPoint, paneMaxWidth, cancellationToken);
        int[] rowOffsets = BuildPixelOffsets(range, true, plan.RowSegments, pixelsPerPoint, paneMaxHeight, cancellationToken);

        int totalWidth = columnOffsets[^1];
        int totalHeight = rowOffsets[^1];
        if (totalWidth <= 0 || totalHeight <= 0)
            throw new InvalidOperationException("The requested screenshot range has no visible cell area.");

        cancellationToken.ThrowIfCancellationRequested();
        var canvas = new Bitmap(totalWidth, totalHeight, PixelFormat.Format32bppArgb);
        var sheet = view.Sheet;

        try
        {
            using var graphics = Graphics.FromImage(canvas);
            graphics.Clear(Color.White);

            for (int rowIndex = 0; rowIndex < plan.RowSegments.Count; rowIndex++)
            {
                for (int columnIndex = 0; columnIndex < plan.ColumnSegments.Count; columnIndex++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    CapturePlanner.Segment rowSegment = plan.RowSegments[rowIndex];
                    CapturePlanner.Segment columnSegment = plan.ColumnSegments[columnIndex];

                    Excel.Range? tileRange = null;
                    Bitmap? shot = null;

                    try
                    {
                        tileRange = GetTileRange(sheet, range, rowSegment, columnSegment);

                        view.EnsureActive();
                        ScrollIntoView(window, tileRange);
                        cancellationToken.ThrowIfCancellationRequested();

                        view.EnsureActive();
                        Rectangle windowBounds = WindowCapture.GetWindowBounds(hwnd);
                        shot = WindowCapture.CaptureWindow(hwnd, windowBounds);

                        EnsureWindowRendered(shot);

                        // Excel clamps scrolling near the sheet edges, so measure how far the tile
                        // actually sits from the pane corner rather than assuming it landed there.
                        int offsetX = (int)Math.Round((Convert.ToDouble((object)tileRange.Left, CultureInfo.InvariantCulture) - GetColumnLeft(sheet, window.ScrollColumn)) * pixelsPerPoint);
                        int offsetY = (int)Math.Round((Convert.ToDouble((object)tileRange.Top, CultureInfo.InvariantCulture) - GetRowTop(sheet, window.ScrollRow)) * pixelsPerPoint);

                        int originX = (int)Math.Round(paneOrigin.X) + offsetX;
                        int originY = (int)Math.Round(paneOrigin.Y) + offsetY;

                        int tileWidth = columnOffsets[columnIndex + 1] - columnOffsets[columnIndex];
                        int tileHeight = rowOffsets[rowIndex + 1] - rowOffsets[rowIndex];
                        if (offsetX < 0 || offsetY < 0 || tileWidth <= 0 || tileHeight <= 0 ||
                            tileWidth > paneMaxWidth - offsetX || tileHeight > paneMaxHeight - offsetY)
                        {
                            throw new InvalidOperationException(
                                "The requested screenshot tile is not fully visible in the worksheet grid. " +
                                "Enlarge the Excel window or capture a smaller range.");
                        }

                        var source = new Rectangle(
                            originX - windowBounds.X,
                            originY - windowBounds.Y,
                            tileWidth,
                            tileHeight);

                        var destination = new Point(columnOffsets[columnIndex], rowOffsets[rowIndex]);

                        DrawTile(graphics, shot, source, destination);
                    }
                    finally
                    {
                        shot?.Dispose();
                        ComUtilities.Release(ref tileRange);
                    }
                }
            }

            plan = plan with { CapturedTiles = plan.RowSegments.Count * plan.ColumnSegments.Count };
            return canvas;
        }
        catch
        {
            canvas.Dispose();
            throw;
        }
    }

    /// <summary>
    /// Screen pixel position of the grid's top-left corner, below the ribbon and headers.
    /// </summary>
    private readonly record struct PaneOrigin(double X, double Y);

    /// <summary>
    /// Measures where the grid starts on screen by scrolling to cell A1, where the pane corner and
    /// the sheet origin coincide.
    ///
    /// <c>PointsToScreenPixelsX/Y</c> mixes the scroll offset into its result in a way that does not
    /// survive a zoom change, so it is only trustworthy at an unscrolled position. Row and column
    /// headers scale with zoom, so this must be measured after the capture zoom is applied.
    /// </summary>
    private static PaneOrigin MeasurePaneOrigin(Excel.Window window)
    {
        window.ScrollRow = 1;
        window.ScrollColumn = 1;

        Thread.Sleep(ViewSettleMs);

        return new PaneOrigin(
            Convert.ToDouble(window.PointsToScreenPixelsX(0)),
            Convert.ToDouble(window.PointsToScreenPixelsY(0)));
    }

    /// <summary>Gets the worksheet point offset of a row's top edge.</summary>
    private static double GetRowTop(Excel.Worksheet sheet, int row)
    {
        Excel.Range? cell = null;
        try
        {
            cell = GetRange(sheet, row, 1, row, 1);
            return Convert.ToDouble((object)cell.Top, CultureInfo.InvariantCulture);
        }
        finally
        {
            ComUtilities.Release(ref cell);
        }
    }

    /// <summary>Gets the worksheet point offset of a column's left edge.</summary>
    private static double GetColumnLeft(Excel.Worksheet sheet, int column)
    {
        Excel.Range? cell = null;
        try
        {
            cell = GetRange(sheet, 1, column, 1, column);
            return Convert.ToDouble((object)cell.Left, CultureInfo.InvariantCulture);
        }
        finally
        {
            ComUtilities.Release(ref cell);
        }
    }

    /// <summary>
    /// Copies a complete tile. Missing pixels must fail capture rather than leave a white gap.
    /// </summary>
    private static void DrawTile(Graphics graphics, Bitmap shot, Rectangle source, Point destination)
    {
        Rectangle clipped = Rectangle.Intersect(source, new Rectangle(0, 0, shot.Width, shot.Height));

        if (source.Width <= 0 || source.Height <= 0 || clipped != source)
        {
            throw new InvalidOperationException(
                "The requested screenshot tile extends outside the captured Excel window. " +
                "No complete image could be produced; restore the window and retry.");
        }

        graphics.DrawImage(shot, new Rectangle(destination, source.Size), source, GraphicsUnit.Pixel);
    }

    /// <summary>
    /// Converts segment sizes in points to cumulative pixel offsets, so adjacent tiles meet without
    /// gaps or overlaps after rounding.
    /// </summary>
    internal static int[] BuildPixelOffsets(Excel.Range range, bool rows, IReadOnlyList<CapturePlanner.Segment> segments,
        double pixelsPerPoint, int paneMax, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var offsets = new int[segments.Count + 1];
        int cursor = 0;
        Excel.Range? items = null;
        try
        {
            items = rows ? range.Rows : range.Columns;
            for (int i = 0; i < segments.Count; i++)
            {
                offsets[i] = cursor;
                var segment = segments[i];
                int renderedSize = segment.RenderedPixels ?? 0;
                for (int index = segment.Start; !segment.RenderedPixels.HasValue && index < segment.Start + segment.Count; index++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    Excel.Range? item = null;
                    try
                    {
                        item = (Excel.Range)items[index];
                        double extent = rows ? Convert.ToDouble((object)item.Height, CultureInfo.InvariantCulture) : Convert.ToDouble((object)item.Width, CultureInfo.InvariantCulture);
                        // Excel rounds each rendered cell to whole pixels, not the summed range height.
                        renderedSize += (int)Math.Round(extent * pixelsPerPoint, MidpointRounding.AwayFromZero);
                    }
                    finally
                    {
                        ComUtilities.Release(ref item);
                    }
                }

                if (renderedSize > paneMax)
                {
                    throw new InvalidOperationException(
                        "A screenshot row or column is larger than the available worksheet viewport. " +
                        "Enlarge the Excel window before capturing this range.");
                }
                cursor = checked(cursor + renderedSize);
            }
        }
        finally
        {
            ComUtilities.Release(ref items);
        }

        offsets[segments.Count] = cursor;

        return offsets;
    }

    /// <summary>Gets the sub-range covered by one tile.</summary>
    private static Excel.Range GetTileRange(Excel.Worksheet sheet, Excel.Range range, CapturePlanner.Segment rowSegment, CapturePlanner.Segment columnSegment)
    {
        Excel.Range? cells = null;
        Excel.Range? topLeft = null;
        Excel.Range? bottomRight = null;

        try
        {
            cells = range.Cells;
            topLeft = (Excel.Range)cells[rowSegment.Start, columnSegment.Start];
            bottomRight = (Excel.Range)cells[rowSegment.Start + rowSegment.Count - 1, columnSegment.Start + columnSegment.Count - 1];

            return sheet.Range[topLeft, bottomRight];
        }
        finally
        {
            ComUtilities.Release(ref bottomRight);
            ComUtilities.Release(ref topLeft);
            ComUtilities.Release(ref cells);
        }
    }

    /// <summary>
    /// Scrolls the tile's top-left cell to the top-left of the pane. Scrolling rather than selecting
    /// keeps the user's selection intact and avoids drawing a selection border into the capture.
    /// </summary>
    private static void ScrollIntoView(Excel.Window window, Excel.Range tileRange)
    {
        window.ScrollRow = Convert.ToInt32(tileRange.Row);
        window.ScrollColumn = Convert.ToInt32(tileRange.Column);

        Thread.Sleep(ViewSettleMs);
    }

    /// <summary>
    /// Rejects an all-one-color window capture. A real Excel window always has chrome, so a uniform
    /// image means Windows produced nothing - typically a locked desktop or a disconnected Remote
    /// Desktop session.
    /// </summary>
    private static void EnsureWindowRendered(Bitmap shot)
    {
        int stepX = Math.Max(1, shot.Width / 16);
        int stepY = Math.Max(1, shot.Height / 16);
        int first = shot.GetPixel(0, 0).ToArgb();

        for (int y = 0; y < shot.Height; y += stepY)
        {
            for (int x = 0; x < shot.Width; x += stepX)
            {
                if (shot.GetPixel(x, y).ToArgb() != first)
                {
                    return;
                }
            }
        }

        throw new InvalidOperationException(
            "The Excel window rendered as a blank image. " +
            "This happens when the desktop is locked or a Remote Desktop session is disconnected. " +
            "Reconnect to an interactive desktop session and retry the screenshot.");
    }

    private static void RestoreActiveSheet(Excel.Application app, Excel.Window previous, object sheet)
    {
        if (app.Hwnd != previous.Hwnd)
        {
            previous.Activate();
            if (app.Hwnd != previous.Hwnd)
                throw new InvalidOperationException("Excel redirected the original window during screenshot restoration.");
        }

        ActivateSheet(sheet);
        VerifyActiveView(app, previous, sheet);
    }

    private static void VerifyActiveView(Excel.Application app, Excel.Window previous, object sheet)
    {
        Excel.Window? active = null;
        try
        {
            active = app.ActiveWindow;
            if (active is null || active.Hwnd != previous.Hwnd)
                throw new InvalidOperationException("Excel redirected the original window during screenshot restoration.");
            VerifyRestoredSheet(active, sheet);
        }
        finally
        {
            ComUtilities.Release(ref active);
        }
    }

    private static void VerifyRestoredSheet(Excel.Window window, object expected)
    {
        object? current = null;
        try
        {
            current = window.ActiveSheet;
            if (!ReferenceEquals(current, expected))
                throw new InvalidOperationException("Excel redirected the original view during screenshot restoration. Check workbook events.");
        }
        finally
        {
            ComUtilities.Release(ref current);
        }
    }

    private static void ActivateSheet(object sheet)
    {
        switch (sheet)
        {
            case Excel.Worksheet worksheet:
                worksheet.Activate();
                break;
            case Excel.Chart chart:
                chart.Activate();
                break;
            case Excel.DialogSheet dialogSheet:
                dialogSheet.Activate();
                break;
            default:
                throw new InvalidOperationException("Excel returned an unsupported active sheet type during screenshot restoration.");
        }
    }

    [DllImport("user32.dll")]
    private static extern bool SetForegroundWindow(IntPtr hWnd);
}
