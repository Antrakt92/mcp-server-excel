using System.Diagnostics;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Tests.Shared;
using Xunit;

namespace Sbroenne.ExcelMcp.ComInterop.Tests.Unit;

[Trait("Layer", "ComInterop")]
[Trait("Category", "Unit")]
[Trait("Feature", "SessionManager")]
[Trait("RequiresExcel", "false")]
[Trait("Speed", "Fast")]
public sealed class TestRunExcelLeftoverCheckTests
{
    [Fact]
    public void VerifyExits_RecordedProcessExited_IsNotReported()
    {
        using var standIn = StartStandIn(seconds: 2);
        using var check = new TestRunExcelLeftoverCheck(_ => true);
        check.Record(IdentityOf(standIn));

        Assert.False(standIn.HasExited);
        check.VerifyExits(TimeSpan.FromSeconds(15));
    }

    [Fact]
    public void VerifyExits_RecordedProcessExitedAbnormally_ReportsIdentityAndNativeCode()
    {
        using var standIn = StartStandIn(seconds: 2, exitCode: -1073741819);
        using var check = new TestRunExcelLeftoverCheck(_ => true);
        var identity = IdentityOf(standIn);
        check.Record(identity);

        var error = Assert.Throws<InvalidOperationException>(() => check.VerifyExits(TimeSpan.FromSeconds(15)));
        Assert.Contains(identity.ToString(), error.Message, StringComparison.Ordinal);
        Assert.Contains("0xC0000005", error.Message, StringComparison.Ordinal);
        Assert.True(standIn.HasExited);
    }

    [Fact]
    public void VerifyExits_RecordedProcessRunning_IsReportedWithoutChangingOwnership()
    {
        // Ends by itself after the test; the check must never stop it.
        using var standIn = StartStandIn(seconds: 30);
        var identity = Assert.IsType<ExcelProcessIdentity>(SessionManager.TrackExcelProcessIdentity(standIn.Id));
        try
        {
            using var check = new TestRunExcelLeftoverCheck(_ => true);
            check.Record(identity);

            var error = Assert.Throws<InvalidOperationException>(() => check.VerifyExits(TimeSpan.FromSeconds(1)));
            Assert.Contains(identity.ToString(), error.Message, StringComparison.Ordinal);
            Assert.Contains("still running", error.Message, StringComparison.Ordinal);
            Assert.False(SessionManager.IsExcelProcessPreserved(identity));
            Assert.Contains(identity, SessionManager.GetTrackedExcelProcesses());
            Assert.False(standIn.HasExited);
        }
        finally
        {
            SessionManager.UntrackExcelProcess(identity);
        }
    }

    [Fact]
    public void VerifyExits_ReportsRunningAndAbnormalProcessesTogether()
    {
        using var failed = StartStandIn(seconds: 2, exitCode: 42);
        using var running = StartStandIn(seconds: 30);
        using var check = new TestRunExcelLeftoverCheck(_ => true);
        var failedIdentity = IdentityOf(failed);
        var runningIdentity = IdentityOf(running);
        check.Record(failedIdentity);
        check.Record(runningIdentity);
        Assert.True(failed.WaitForExit(TimeSpan.FromSeconds(15)));

        var error = Assert.Throws<InvalidOperationException>(() => check.VerifyExits(TimeSpan.Zero));
        Assert.Contains($"{failedIdentity} exited with code 0x0000002A", error.Message, StringComparison.Ordinal);
        Assert.Contains($"{runningIdentity} is still running", error.Message, StringComparison.Ordinal);
        Assert.False(running.HasExited);
    }

    [Fact]
    public void ScopeFailure_IdentifiesOnlyItsOwnExit_AndPreservesAssemblyEvidence()
    {
        using var failed = StartStandIn(seconds: 2, exitCode: unchecked((int)0xC0000409));
        using var other = StartStandIn(seconds: 2);
        var identity = IdentityOf(failed);
        var neighbor = IdentityOf(other);
        using var check = new TestRunExcelLeftoverCheck(_ => true);
        check.Record(identity);
        check.Record(neighbor);
        Assert.True(failed.WaitForExit(TimeSpan.FromSeconds(15)));

        var reused = identity with { StartedAtUtcFileTime = identity.StartedAtUtcFileTime - 1 };
        Assert.Null(check.FindScopeFailure([neighbor, reused]));
        var scoped = Assert.IsType<InvalidOperationException>(check.FindScopeFailure([identity]));
        Assert.Contains(identity.ToString(), scoped.Message, StringComparison.Ordinal);
        Assert.Contains("0xC0000409", scoped.Message, StringComparison.Ordinal);
        Assert.DoesNotContain(neighbor.ToString(), scoped.Message, StringComparison.Ordinal);

        var assembly = Assert.Throws<InvalidOperationException>(() => check.VerifyExits(TimeSpan.Zero));
        Assert.Contains(identity.ToString(), assembly.Message, StringComparison.Ordinal);
        Assert.Contains("0xC0000409", assembly.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void HostExitReporting_DoesNotTerminateTrackedProcess()
    {
        using var standIn = StartStandIn(seconds: 3);
        var identity = IdentityOf(standIn);

        SessionManager.ReportExcelProcessesLeftOnHostExitForTests([identity]);

        Assert.False(standIn.HasExited);
        Assert.True(standIn.WaitForExit(TimeSpan.FromSeconds(10)));
    }

    [Fact]
    public void Record_StartTimeDoesNotMatch_IsNotReported()
    {
        using var standIn = StartStandIn(seconds: 30);
        using var check = new TestRunExcelLeftoverCheck(_ => true);
        var identity = IdentityOf(standIn);
        check.Record(identity with { StartedAtUtcFileTime = identity.StartedAtUtcFileTime - 1 });

        check.VerifyExits(TimeSpan.Zero);
    }

    [Fact]
    public void Record_NotExcel_IsNotReported()
    {
        using var standIn = StartStandIn(seconds: 30);
        using var check = new TestRunExcelLeftoverCheck();
        check.Record(IdentityOf(standIn));

        check.VerifyExits(TimeSpan.Zero);
    }

    private static Process StartStandIn(int seconds, int exitCode = 0) =>
        Process.Start(new ProcessStartInfo("pwsh")
        {
            ArgumentList = { "-NoProfile", "-Command", $"Start-Sleep -Seconds {seconds}; exit {exitCode}" },
            UseShellExecute = false,
            CreateNoWindow = true
        })!;

    private static ExcelProcessIdentity IdentityOf(Process process) =>
        new(process.Id, process.StartTime.ToUniversalTime().ToFileTimeUtc());
}
