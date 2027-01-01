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
            check = _current ?? throw new InvalidOperationException("The Excel leftover check was not started.");
            _current = null;
        }

        SessionManager.ExcelProcessIdentityTracked -= check.Record;
        using (check)
        {
            check.VerifyExits(ExitWait);
        }
    }

    internal void VerifyExits(TimeSpan wait)
    {
        var elapsed = Stopwatch.StartNew();
        var problems = new List<string>();
        foreach (var (identity, process) in _started)
        {
            var remaining = wait - elapsed.Elapsed;
            if (!process.WaitForExit(remaining > TimeSpan.Zero ? remaining : TimeSpan.Zero))
                problems.Add($"{identity} is still running");
            else
            {
                var code = process.ExitCode;
                if (SessionDiagnostics.IsEnabled)
                    SessionDiagnostics.WriteStdErr($"[TEST-EXCEL-EXIT] PID={identity.ProcessId} FILETIME={identity.StartedAtUtcFileTime} CODE=0x{code:X8}");
                if (code != 0)
                    problems.Add($"{identity} exited with code 0x{code:X8}");
            }
        }
        if (problems.Count != 0)
            throw new InvalidOperationException(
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
