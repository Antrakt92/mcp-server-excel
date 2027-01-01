using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Utilities;

/// <summary>
/// Owns the window reference for a worksheet view. The batch owns the context and
/// the caller keeps the worksheet alive. Excel events can redirect activation
/// and selection without reporting a COM error.
/// </summary>
internal sealed class WorksheetViewTarget : IDisposable
{
    private readonly ExcelContext _context;
    private readonly string _name;
    private Excel.Window? _window;

    internal Excel.Worksheet Sheet { get; }
    internal Excel.Window Window => _window ?? throw new ObjectDisposedException(nameof(WorksheetViewTarget));
    internal IntPtr Handle { get; }

    private WorksheetViewTarget(ExcelContext context, Excel.Window window, Excel.Worksheet sheet, string name)
    {
        _context = context;
        _window = window;
        Sheet = sheet;
        _name = name;
        Handle = new IntPtr(window.Hwnd);
    }

    internal static void RequireVisible(Excel.Worksheet sheet, string name)
    {
        if (sheet.Visible != Excel.XlSheetVisibility.xlSheetVisible)
            throw new InvalidOperationException($"Cannot activate hidden worksheet '{name}'.");
    }

    internal static WorksheetViewTarget Bind(ExcelContext context, Excel.Worksheet sheet, string name)
    {
        // Activating a hidden worksheet can switch Excel to a different visible tab.
        RequireVisible(sheet, name);
        Excel.Windows? windows = null;
        Excel.Window? window = null;
        try
        {
            windows = context.Book.Windows;
            window = windows[1];
            var target = new WorksheetViewTarget(context, window, sheet, name);
            window = null; // ownership transferred to the caller
            return target;
        }
        finally
        {
            ComUtilities.Release(ref window);
            ComUtilities.Release(ref windows);
        }
    }

    internal void Activate()
    {
        var window = Window;
        var sheet = Sheet;
        window.Activate();
        EnsureActive(checkSheet: false);
        sheet.Activate();
        EnsureActive();
    }

    internal void EnsureActive(bool checkSheet = true)
    {
        Excel.Window? active = null;
        Excel.Workbook? workbook = null;
        object? worksheet = null;
        try
        {
            active = _context.App.ActiveWindow;
            workbook = _context.App.ActiveWorkbook;
            if (active is not null && ReferenceEquals(workbook, _context.Book)
                && (Handle == IntPtr.Zero ? ReferenceEquals(active, Window) : new IntPtr(active.Hwnd) == Handle))
            {
                if (!checkSheet)
                    return;
                worksheet = active.ActiveSheet;
                var requested = Sheet;
                if (ReferenceEquals(worksheet, requested) && string.Equals(requested.Name, _name, StringComparison.OrdinalIgnoreCase))
                    return;
            }

            throw new InvalidOperationException(
                $"Excel switched away from the requested window or worksheet '{_name}'. Check workbook events and the active view before retrying.");
        }
        finally
        {
            ComUtilities.Release(ref worksheet);
            ComUtilities.Release(ref workbook);
            ComUtilities.Release(ref active);
        }
    }

    public void Dispose() => ComUtilities.Release(ref _window);
}
