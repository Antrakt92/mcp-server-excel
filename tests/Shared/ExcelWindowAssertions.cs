using Sbroenne.ExcelMcp.ComInterop.Session;
using Xunit;

namespace Sbroenne.ExcelMcp.Tests.Shared;

// Process.MainWindowHandle can point to an input indicator while the workbook is hidden.
internal static class ExcelWindowAssertions
{
    internal static string RequireHidden(ExcelProcessIdentity identity, nint workbookHwnd)
    {
        var windows = MainWindows(identity).ToArray();
        var expected = ExcelProcessWindowProbe.WindowId(workbookHwnd);
        Assert.Contains(windows, window => window.WindowId == expected);
        Assert.All(windows, window => Assert.False(window.IsVisible));
        return expected;
    }

    internal static bool IsVisible(ExcelProcessIdentity identity, string? windowId = null)
    {
        var windows = MainWindows(identity);
        return windowId is null
            ? windows.Any(window => window.IsVisible)
            : Assert.Single(windows, window => window.WindowId == windowId).IsVisible;
    }

    private static IEnumerable<ExcelProcessWindow> MainWindows(ExcelProcessIdentity identity)
    {
        var snapshot = ExcelProcessWindowProbe.Read(identity, CancellationToken.None);
        Assert.Equal(ExcelProcessWindowStatus.Observed, snapshot.Status);
        return snapshot.Windows.Where(window => window.Kind == ExcelProcessWindowProbe.MainKind);
    }
}
