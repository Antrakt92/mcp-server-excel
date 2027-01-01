using System.Collections.Concurrent;
using System.Diagnostics;
using Sbroenne.ExcelMcp.ComInterop.Session;

namespace Sbroenne.ExcelMcp.Tests.Shared;

/// <summary>
/// Uses retained handles to check both process exit and exit code for Excel
/// instances tracked by this test host. It never closes or stops Excel.
/// </summary>
internal sealed class TestRunExcelLeftoverCheck : IDisposable
{
    private static readonly TimeSpan ExitWait = TimeSpan.FromSeconds(15);
    private static readonly object Gate = new();
    private static TestRunExcelLeftoverCheck? _current;
    private readonly ConcurrentDictionary<ExcelProcessIdentity, Process> _started = new();
    private readonly Func<Process, bool> _isExcel;

    internal TestRunExcelLeftoverCheck(Func<Process, bool>? isExcel = null) =>
        _isExcel = isExcel ?? (process => string.Equals(process.ProcessName, "EXCEL", StringComparison.OrdinalIgnoreCase));

    internal static TestRunExcelLeftoverCheck Current
    {
        get
        {
            lock (Gate)
                return _current ?? throw new InvalidOperationException("The Excel leftover check was not started.");
        }
    }

    internal static void Start()
    {
        lock (Gate)
        {
            if (_current is null)
            {
                _current = new TestRunExcelLeftoverCheck();
                SessionManager.ExcelProcessIdentityTracked += _current.Record;
            }
        }
    }

    internal static void Finish()
    {
        TestRunExcelLeftoverCheck check;
        lock (Gate)
        {
            check = Current;
            _current = null;
        }

        SessionManager.ExcelProcessIdentityTracked -= check.Record;
        using (check)
        {
            check.VerifyExits();
        }
    }

    // A scope can finish before assembly teardown. Inspect only its exact identities
    // and leave all retained handles available to the independent assembly check.
    internal InvalidOperationException? FindScopeFailure(IReadOnlyCollection<ExcelProcessIdentity> identities) =>
        FindFailure(identities, ExitWait, reportExits: false);

    internal bool AllRecordedExited => _started.Values.All(process => process.WaitForExit(TimeSpan.Zero));

    internal void VerifyExits(TimeSpan? wait = null)
    {
        if (FindFailure(_started.Keys, wait ?? ExitWait, reportExits: true) is { } failure)
            throw failure;
    }

    private InvalidOperationException? FindFailure(IEnumerable<ExcelProcessIdentity> identities, TimeSpan wait, bool reportExits)
    {
        var elapsed = Stopwatch.StartNew();
        var problems = new List<string>();
        foreach (var identity in identities)
        {
            var remaining = wait - elapsed.Elapsed;
            if (remaining < TimeSpan.Zero)
                remaining = TimeSpan.Zero;

            if (!_started.TryGetValue(identity, out var process))
            {
                // Late registrations and non-Excel stand-ins have no retained handle.
                // Keep the original liveness check without guessing an exit code.
                if (!SpinWait.SpinUntil(() => OwnedProcessGuard.TryConfirmExited(identity), remaining))
                    problems.Add($"Excel is still running after shutdown or its exit is unknown: {identity}");
            }
            else if (!process.WaitForExit(remaining))
                problems.Add($"{identity} is still running");
            else
            {
                var code = process.ExitCode;
                if (reportExits && SessionDiagnostics.IsEnabled)
                    SessionDiagnostics.WriteStdErr($"[TEST-EXCEL-EXIT] PID={identity.ProcessId} FILETIME={identity.StartedAtUtcFileTime} CODE=0x{code:X8}");
                if (code != 0)
                    problems.Add($"{identity} exited with code 0x{code:X8}");
            }
        }
        return problems.Count == 0
            ? null
            : new InvalidOperationException(
                $"Excel started by this test run did not exit cleanly. {string.Join(". ", problems)}. " +
                "Tests do not close or stop Excel. Check the original operation and process exit separately.");
    }

    internal void Record(ExcelProcessIdentity identity)
    {
        // Tracking tests register the test host itself as a stand-in for Excel.
        if (identity.ProcessId == Environment.ProcessId)
        {
            return;
        }

        Process process;
        try
        {
            process = Process.GetProcessById(identity.ProcessId);
        }
        catch (ArgumentException)
        {
            return; // Already exited.
        }

        var retained = false;
        try
        {
            // Keep the original handle so a later process reusing this ID cannot be mistaken for it.
            _ = process.SafeHandle;
            retained = process.StartTime.ToUniversalTime().ToFileTimeUtc() == identity.StartedAtUtcFileTime
                && _isExcel(process)
                && _started.TryAdd(identity, process);
        }
        catch (InvalidOperationException) when (process.HasExited)
        {
        }
        finally
        {
            if (!retained)
            {
                process.Dispose();
            }
        }
    }

    public void Dispose()
    {
        foreach (var process in _started.Values)
        {
            process.Dispose();
        }

        _started.Clear();
    }
}
