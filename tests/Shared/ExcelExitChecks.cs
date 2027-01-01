using System.Collections.Concurrent;
using System.Diagnostics;
using System.Globalization;
using System.Text.Json;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Xunit;

namespace Sbroenne.ExcelMcp.Tests.Shared;

// Separate product workers do not raise process tracking events in the test host.
// Retain the exact process at open, independently of the controller's close history.
internal sealed class ExcelExitChecks
{
    private static readonly TimeSpan ExitWait = TimeSpan.FromSeconds(10);
    private readonly ConcurrentDictionary<string, ExcelNativeProcessObserver> _started = new(StringComparer.Ordinal);

    internal static ExcelNativeProcessObserver Capture(JsonElement opened)
    {
        var process = opened.GetProperty("excelProcess");
        Assert.Equal("confirmed", process.GetProperty("status").GetString());
        return ExcelNativeProcessObserver.Capture(ReadIdentity(process));
    }

    private static ExcelProcessIdentity ReadIdentity(JsonElement result) =>
        new(result.GetProperty("processId").GetInt32(),
            long.Parse(result.GetProperty("startedAtUtcFileTime").GetString()!, NumberStyles.None, CultureInfo.InvariantCulture));

    internal void Track(string sessionId, JsonElement opened)
    {
        var observer = Capture(opened);
        if (!_started.TryAdd(sessionId, observer))
        {
            observer.Dispose();
            throw new InvalidOperationException($"Duplicate Excel session ID: {sessionId}.");
        }
    }

    internal static void RequireNoCloseWarnings(JsonElement result)
    {
        if (result.TryGetProperty("warnings", out var warnings))
            Assert.Empty(warnings.EnumerateArray());
    }

    internal static void RequireCleanServiceStop(JsonElement result)
    {
        Assert.True(result.GetProperty("success").GetBoolean(), result.ToString());
        var data = result.GetProperty("data");
        Assert.False(data.TryGetProperty("shutdownWarning", out var warning) && warning.ValueKind != JsonValueKind.Null,
            result.ToString());
        Assert.Equal(0, data.GetProperty("retainedExcelProcessCount").GetInt32());
        Assert.Empty(data.GetProperty("retainedExcelProcesses").EnumerateArray());
    }

    internal void VerifyReceipts(JsonElement listing)
    {
        Assert.NotEmpty(_started);
        foreach (var (sessionId, observer) in _started)
        {
            var receipt = Assert.Single(listing.GetProperty("recentCloseAttempts").EnumerateArray(),
                entry => entry.GetProperty("sessionId").GetString() == sessionId);
            RequireCleanReceipt(receipt, observer.Identity);
        }
    }

    internal static void RequireCleanReceipt(JsonElement receipt, ExcelProcessIdentity expected)
    {
        Assert.True(receipt.GetProperty("closeConfirmed").GetBoolean());
        Assert.True(receipt.GetProperty("sessionReleased").GetBoolean());
        Assert.Equal(expected, ReadIdentity(receipt));
        var exit = receipt.GetProperty("nativeExit");
        Assert.Equal(expected, ReadIdentity(exit));
        Assert.Equal("Exited", exit.GetProperty("state").GetString());
        Assert.Equal(0u, exit.GetProperty("exitCode").GetUInt32());
        Assert.Equal("0x00000000", exit.GetProperty("exitCodeHex").GetString());
        Assert.Equal(JsonValueKind.Null, exit.GetProperty("nativeError").ValueKind);
    }

    internal static void RequireCleanExit(ExcelNativeProcessObserver observer, TimeSpan? remaining = null)
    {
        var wait = remaining ?? ExitWait;
        Assert.True(SpinWait.SpinUntil(() => observer.Observe().State != ExcelNativeProcessState.Alive,
            wait > TimeSpan.Zero ? wait : TimeSpan.Zero), $"The test-owned Excel process is still running: {observer.Identity}.");
        var exit = observer.Observe();
        var code = exit.ExitCode is { } value ? $"0x{value:X8}" : "unavailable";
        Assert.True(exit is { State: ExcelNativeProcessState.Exited, ExitCode: 0, NativeError: null },
            $"Expected a clean Excel exit for {exit.Identity}. State={exit.State}, code={code}, error={exit.NativeError}.");
    }

    internal void VerifyAndDispose(List<Exception> failures)
    {
        var elapsed = Stopwatch.StartNew();
        foreach (var observer in _started.Values)
        {
            var problem = Record.Exception(() =>
            {
                using (observer)
                    RequireCleanExit(observer, ExitWait - elapsed.Elapsed);
            });
            if (problem is not null)
                failures.Add(problem);
        }
        _started.Clear();
    }
}
