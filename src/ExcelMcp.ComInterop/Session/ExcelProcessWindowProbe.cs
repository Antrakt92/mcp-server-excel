using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.Json.Serialization;

namespace Sbroenne.ExcelMcp.ComInterop.Session;

internal enum ExcelProcessWindowStatus
{
    [JsonStringEnumMemberName("observed")]
    Observed,
    [JsonStringEnumMemberName("partial")]
    Partial,
    [JsonStringEnumMemberName("unavailable")]
    Unavailable
}

internal readonly record struct ExcelProcessWindowBounds(int Left, int Top, int Right, int Bottom);

internal sealed record ExcelProcessWindow(string WindowId, string Kind, bool IsVisible, ExcelProcessWindowBounds Bounds,
    bool IsEnabled, uint? Dpi, string? OwnerWindowId);

internal sealed record ExcelProcessWindowSnapshot(
    ExcelProcessWindowStatus Status, IReadOnlyList<ExcelProcessWindow> Windows,
    DateTimeOffset? ObservedAtUtc = null, string? CoordinateSpace = null)
{
    internal static ExcelProcessWindowSnapshot Unavailable { get; } = new(ExcelProcessWindowStatus.Unavailable, []);
}

/// <summary>Reads top-level window metadata from the current desktop without contacting Excel or its UI thread.</summary>
internal static class ExcelProcessWindowProbe
{
    internal const string MainKind = "excel-main";
    internal const string FormKind = "vba-user-form";
    private const int MaximumWindows = 64;
    private static readonly TimeSpan EnumerationBudget = TimeSpan.FromMilliseconds(500);

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "The optional snapshot returns unavailable if Windows cannot retain or verify the exact read-only process handle.")]
    internal static ExcelProcessWindowSnapshot Read(ExcelProcessIdentity identity, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        try
        {
            using var observer = ExcelNativeProcessObserver.Capture(identity);
            if (observer.Observe().State != ExcelNativeProcessState.Alive)
                return ExcelProcessWindowSnapshot.Unavailable;

            var windows = new List<ExcelProcessWindow>();
            var buffer = new char[256];
            var incomplete = false;
            var observedAtUtc = DateTimeOffset.UtcNow;
            var started = Stopwatch.GetTimestamp();
            var completed = EnumDesktopWindows(nint.Zero, (window, _) =>
            {
                if (cancellationToken.IsCancellationRequested || Stopwatch.GetElapsedTime(started) >= EnumerationBudget)
                    return false;
                if (!MatchesProcess(window, identity.ProcessId))
                    return true;
                if (windows.Count >= MaximumWindows)
                    return false;

                var length = GetClassName(window, buffer, buffer.Length);
                var isVisible = IsWindowVisible(window);
                var enabled = IsWindowEnabled(window);
                var dpi = GetDpiForWindow(window);
                var owner = GetWindow(window, 4); // GW_OWNER, never return handles from another process.
                var ownerId = owner != 0 && MatchesProcess(owner, identity.ProcessId) ? WindowId(owner) : null;
                if (dpi == 0)
                    incomplete = true;
                if (length == 0 || !GetWindowRect(window, out var rect) || !MatchesProcess(window, identity.ProcessId))
                {
                    incomplete = true;
                    return true;
                }

                var kind = buffer.AsSpan(0, length) switch
                {
                    "#32770" => "dialog",
                    ExcelDialogProbe.VbeWindowClass => "vba-editor",
                    "XLMAIN" => MainKind,
                    "ThunderDFrame" or "ThunderXFrame" => FormKind,
                    _ => "other"
                };
                windows.Add(new(WindowId(window), kind, isVisible,
                    new(rect.Left, rect.Top, rect.Right, rect.Bottom), enabled, dpi == 0 ? null : dpi, ownerId));
                return true;
            }, nint.Zero);

            cancellationToken.ThrowIfCancellationRequested();
            // The retained process must be live throughout the enumeration. No results can follow a reused PID.
            if (observer.Observe().State != ExcelNativeProcessState.Alive || windows.Count == 0)
                return ExcelProcessWindowSnapshot.Unavailable;

            return new(completed && !incomplete ? ExcelProcessWindowStatus.Observed : ExcelProcessWindowStatus.Partial,
                windows, observedAtUtc, "win32-screen-dpi-virtualized");
        }
        catch (Win32Exception)
        {
            return ExcelProcessWindowSnapshot.Unavailable;
        }
        catch (InvalidOperationException)
        {
            return ExcelProcessWindowSnapshot.Unavailable;
        }
    }

    internal static string WindowId(nint handle) => "0x" + handle.ToString("X", CultureInfo.InvariantCulture);

    [DllImport("user32.dll")]
    private static extern uint GetDpiForWindow(nint window);

    [DllImport("user32.dll")]
    private static extern nint GetWindow(nint window, uint command);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool IsWindowEnabled(nint window);

    private static bool MatchesProcess(nint window, int processId) =>
        GetWindowThreadProcessId(window, out var ownerProcessId) != 0 && ownerProcessId == processId;

    private delegate bool WindowCallback(nint window, nint parameter);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool EnumDesktopWindows(nint desktop, WindowCallback callback, nint parameter);

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(nint window, out uint processId);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(nint window, [Out] char[] className, int maximum);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool IsWindowVisible(nint window);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetWindowRect(nint window, out NativeRect rectangle);

    [StructLayout(LayoutKind.Sequential)]
    private struct NativeRect
    {
        internal int Left;
        internal int Top;
        internal int Right;
        internal int Bottom;
    }
}
