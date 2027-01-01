using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.Json;
using Sbroenne.ExcelMcp.CLI.Infrastructure;
using Sbroenne.ExcelMcp.CLI.Tests.Helpers;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Service;
using Sbroenne.ExcelMcp.Service.Workers;
using Sbroenne.ExcelMcp.Tests.Shared;
using Xunit;

namespace Sbroenne.ExcelMcp.CLI.Tests.Integration;

[Collection("Sequential")]
[Trait("Layer", "CLI")]
[Trait("Category", "Integration")]
[Trait("Feature", "ServiceDaemon")]
[Trait("RequiresExcel", "true")]
[Trait("Speed", "Slow")]
public sealed class ShutdownHandoverTests(Xunit.Abstractions.ITestOutputHelper output)
{
    [Theory]
    [InlineData(false, false, false)]
    [InlineData(true, false, false)]
    [InlineData(false, true, false)]
    [InlineData(false, false, true)]
    public async Task ServiceStop_PreservesWorkbookAcrossDaemonExitAndRestart(
        bool retainedOwnership, bool blockedWorker, bool crashedController)
    {
        var path = Path.Join(Path.GetTempPath(), $"shutdown-handover-{Guid.NewGuid():N}.xlsx");
        var environment = new Dictionary<string, string>
        {
            ["EXCELMCP_CLI_PIPE"] = $"excelmcp-handover-{Guid.NewGuid():N}"
        };
        ExcelNativeProcessObserver? first = null;
        ExcelNativeProcessObserver? second = null;
        string? sessionId = null;
        var failures = new List<Exception>();
        try
        {
            var created = await RunAsync(["session", "create", path]);
            sessionId = created.GetProperty("sessionId").GetString()!;
            first = CaptureProcess(created);
            var ownedIdentity = first.Identity;
            // Only the test that created this instance may reclaim it for cleanup.
            SessionManager.TrackExcelProcess(ownedIdentity);
            var initialDiscovery = await RunAsync(["session", "discover"]);
            var ownedBook = FindTestWorkbook(initialDiscovery);
            Assert.Equal(ownedIdentity.ProcessId, ownedBook.GetProperty("processId").GetInt32());
            await RunAsync(["range", "set-values", "--session", sessionId, "--sheet-name", "Sheet1",
                "--range-address", "A1", "--values", """[["left open"]]"""]);
            var pipeName = environment["EXCELMCP_CLI_PIPE"];
            var recorded = DaemonProcessTracker.ReadProcessSnapshot(pipeName).Snapshot!;
            var originalWorker = Assert.Single(new WorkerRegistry().Read(), record =>
                record.Controller.ProcessId == recorded.DaemonProcess.ProcessId && record.Excel == ownedIdentity);
            if (crashedController)
            {
                // The worker can also have a hidden, empty XLMAIN. Identify the root of the workbook's EXCEL7.
                var nativeWindows = RunningExcelWindows.FindNative();
                Assert.DoesNotContain(nativeWindows.Errors, error => error.ProcessId == ownedIdentity.ProcessId);
                var documentWindow = Assert.Single(nativeWindows.Windows, window => window.Process == ownedIdentity);
                Assert.Empty(documentWindow.AlternateHandles ?? []);
                const uint GaRoot = 2;
                var hiddenWindow = ExcelWindowAssertions.RequireHidden(ownedIdentity, GetAncestor(documentWindow.Handle, GaRoot));
                using var daemon = Process.GetProcessById(recorded.DaemonProcess.ProcessId);
                Assert.Equal(recorded.DaemonProcess.StartedAtUtcFileTime,
                    daemon.StartTime.ToUniversalTime().ToFileTimeUtc());
                _ = daemon.Handle;
                daemon.Kill();
                await daemon.WaitForExitAsync().WaitAsync(TimeSpan.FromSeconds(5));
                sessionId = null;
                Assert.True(SpinWait.SpinUntil(
                    () => ExcelWindowAssertions.IsVisible(ownedIdentity, hiddenWindow),
                    TimeSpan.FromSeconds(8)), "Losing the controller must reveal the same workbook window.");
            }
            if (blockedWorker)
            {
                using var worker = Process.GetProcessById(originalWorker.Worker.ProcessId);
                Assert.Equal(originalWorker.Worker, WorkerProcess.From(worker));
                Assert.Equal(0, NtSuspendProcess(worker.Handle));
                try
                {
                    var controlWait = Stopwatch.StartNew();
                    var responsive = await RunAsync(["service", "status"]);
                    Assert.True(responsive.GetProperty("running").GetBoolean());
                    Assert.Equal(1, responsive.GetProperty("sessionCount").GetInt32());
                    Assert.True(controlWait.Elapsed < TimeSpan.FromSeconds(5));
                    var list = await RunAsync(["session", "list"]);
                    Assert.Equal(sessionId, Assert.Single(list.GetProperty("sessions").EnumerateArray())
                        .GetProperty("sessionId").GetString());
                    var stopping = Stopwatch.StartNew();
                    var stop = await RunAsync(["service", "stop"]);
                    sessionId = null;
                    Assert.True(stopping.Elapsed < TimeSpan.FromSeconds(12));
                    Assert.Contains(originalWorker.Worker.ProcessId.ToString(System.Globalization.CultureInfo.InvariantCulture),
                        stop.GetProperty("shutdownWarning").GetString());
                    Assert.False(worker.HasExited);
                    Assert.Equal(ExcelNativeProcessState.Alive, first.Observe().State);
                }
                finally
                {
                    Assert.Equal(0, NtResumeProcess(worker.Handle));
                }
            }
            else
            {
                await StopAndCheckAsync();
            }
            if (retainedOwnership)
            {
                // Recreate the durable state of an earlier owner without killing Excel's automation host.
                DaemonProcessTracker.Clear(pipeName);
                var earlierService = DaemonProcessTracker.RegisterProcess(pipeName,
                    recorded.DaemonProcess.ProcessId, recorded.DaemonProcess.StartedAtUtcFileTime);
                DaemonProcessTracker.RecordExcelProcesses(pipeName, earlierService, recorded.ExcelProcesses.ToArray());
            }
            var stopped = await RunAsync(["service", "stop"]);
            var retained = retainedOwnership || blockedWorker || crashedController;
            Assert.Equal(retained ? 1 : 0, stopped.GetProperty("retainedExcelProcessCount").GetInt32());
            Assert.Equal(ExcelNativeProcessState.Alive, first.Observe().State);
            sessionId = null;

            await RunAsync(["service", "start"]);
            var status = await RunAsync(["service", "status"]);
            Assert.Equal(retained ? 1 : 0, status.GetProperty("retainedExcelProcessCount").GetInt32());
            if (retained)
            {
                var remaining = Assert.Single(status.GetProperty("retainedExcelProcesses").EnumerateArray());
                Assert.Equal(ownedIdentity.ProcessId, remaining.GetProperty("processId").GetInt32());
                Assert.Equal("unknown", remaining.GetProperty("workbookState").GetString());
                Assert.Equal(DateTime.FromFileTimeUtc(ownedIdentity.StartedAtUtcFileTime),
                    remaining.GetProperty("startTime").GetDateTime());
            }
            var empty = await RunAsync(["session", "list"]);
            Assert.Empty(empty.GetProperty("sessions").EnumerateArray());
            var discovery = await RunAsync(["session", "discover"]);
            // Keep the global discovery failure, but finish the handover for our verified process.
            var book = FindTestWorkbook(discovery);
            Assert.False(book.GetProperty("saved").GetBoolean());
            Assert.Equal(ownedIdentity.ProcessId, book.GetProperty("processId").GetInt32());
            Assert.Equal(ExcelNativeProcessState.Alive, first.Observe().State);
            var attached = await RunAsync(["session", "attach", "--workbook-id", book.GetProperty("workbookId").GetString()!]);
            sessionId = attached.GetProperty("sessionId").GetString()!;
            if (blockedWorker || crashedController)
            {
                var reclaimed = Assert.Single(new WorkerRegistry().Read(), record =>
                    record.Excel == ownedIdentity && record.Worker.IsAlive());
                Assert.Equal(originalWorker.Worker, reclaimed.Worker);
                Assert.NotEqual(originalWorker.Controller, reclaimed.Controller);
            }
            var info = await RunAsync(["workbook", "get-info", "--session", sessionId]);
            Assert.False(info.GetProperty("saved").GetBoolean());
            var values = await RunAsync(["range", "get-values", "--session", sessionId,
                "--sheet-name", "Sheet1", "--range-address", "A1"]);
            Assert.Equal("left open", values.GetProperty("values")[0][0].GetString());
            await StopAndCheckAsync();
            await CloseHandedOverWorkbookAsync(first, required: true);
            RequireCleanExit(first);
            first.Dispose();
            first = null;

            var reopened = await RunAsync(["session", "open", path]);
            sessionId = reopened.GetProperty("sessionId").GetString()!;
            second = CaptureProcess(reopened);
            values = await RunAsync(["range", "get-values", "--session", sessionId,
                "--sheet-name", "Sheet1", "--range-address", "A1"]);
            Assert.Equal(JsonValueKind.Null, values.GetProperty("values")[0][0].ValueKind);
            var closedId = sessionId;
            sessionId = null; // Never replay a close if the response is lost.
            await RunAsync(["session", "close", "--session", closedId, "--save", "false"]);
            var listing = await RunAsync(["session", "list"]);
            Assert.Empty(listing.GetProperty("sessions").EnumerateArray());
            var receipt = Assert.Single(listing.GetProperty("recentCloseAttempts").EnumerateArray(),
                entry => entry.GetProperty("sessionId").GetString() == closedId);
            Assert.True(receipt.GetProperty("closeConfirmed").GetBoolean());
            Assert.True(receipt.GetProperty("sessionReleased").GetBoolean());
            Assert.Equal(second.Identity, ReadIdentity(receipt));
        }
        catch (Exception ex)
        {
            failures.Add(ex);
        }
        finally
        {
            if (sessionId is not null)
                await CleanupAsync(() => RunAsync(["session", "close", "--session", sessionId, "--save", "false"]));
            await CleanupAsync(StopAndCheckAsync);
            if (first is not null && first.Observe().State == ExcelNativeProcessState.Alive)
                await CleanupAsync(() => CloseHandedOverWorkbookAsync(first, required: false));

            // The first instance must have exited before reopening. A failed
            // capture leaves no verified process, so preserve the fixture.
            using var observer = first ?? second;
            if (observer is not null)
            {
                if (Record.Exception(() => RequireCleanExit(observer)) is { } problem)
                    failures.Add(problem);
                if (observer.Observe().State == ExcelNativeProcessState.Exited
                    && Record.Exception(() => File.Delete(path)) is { } deletion)
                    failures.Add(deletion);
            }
        }
        if (failures.Count == 1)
            System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failures[0]).Throw();
        if (failures.Count > 1)
            throw new AggregateException(failures);

        JsonElement FindTestWorkbook(JsonElement discovery)
        {
            if (Record.Exception(() =>
            {
                Assert.True(discovery.GetProperty("complete").GetBoolean());
                Assert.Empty(discovery.GetProperty("errors").EnumerateArray());
            }) is { } problem)
                failures.Add(problem);
            return Assert.Single(discovery.GetProperty("workbooks").EnumerateArray(),
                book => book.TryGetProperty("location", out var location)
                    && string.Equals(location.GetString(), path, StringComparison.OrdinalIgnoreCase));
        }

        async Task CleanupAsync(Func<Task> action)
        {
            if (await Record.ExceptionAsync(action) is { } problem)
                failures.Add(problem);
        }

        async Task StopAndCheckAsync()
        {
            var stop = await RunAsync(["service", "stop"]);
            sessionId = null;
            Assert.False(stop.TryGetProperty("shutdownWarning", out var warning), warning.ToString());
        }

        async Task CloseHandedOverWorkbookAsync(ExcelNativeProcessObserver observer, bool required)
        {
            using var cleanup = new ExcelMcpService();
            try
            {
                var discovery = await cleanup.SessionManager.DiscoverOpenWorkbooksAsync(observer.Identity);
                // Keep failures from other applications without abandoning this fixture.
                foreach (var error in discovery.Errors)
                {
                    if (error.ProcessId is null || error.ProcessId == observer.Identity.ProcessId)
                        throw new InvalidOperationException(error.Message);
                    failures.Add(new InvalidOperationException(error.Message));
                }
                var books = discovery.Workbooks.Where(candidate =>
                    candidate.ProcessId == observer.Identity.ProcessId
                    && string.Equals(candidate.Location, path, StringComparison.OrdinalIgnoreCase)).ToArray();
                if (books.Length == 0 && !required)
                    return;
                var selected = Assert.Single(books);
                Assert.Equal(ExcelNativeProcessState.Alive, observer.Observe().State);
                var session = cleanup.SessionManager.AttachWorkbook(selected.WorkbookId);
                Assert.Equal(observer.Identity, cleanup.SessionManager.GetSessionProcessIdentity(session.SessionId));
                var closed = await cleanup.ProcessAsync(new ServiceRequest
                {
                    Command = "session.close",
                    SessionId = session.SessionId,
                    Args = """{"save":false}"""
                });
                Assert.True(closed.Success, closed.ErrorMessage);
            }
            finally
            {
                if (cleanup.RequestShutdown() is { } report)
                    failures.Add(new InvalidOperationException(report));
            }
        }

        async Task<JsonElement> RunAsync(string[] arguments)
        {
            output.WriteLine($"Starting: {string.Join(' ', arguments)}");
            var result = await CliProcessHelper.RunAsync(arguments, timeoutMs: 120000, environmentVariables: environment);
            output.WriteLine($"Finished: {result.Stdout}");
            Assert.True(result.ExitCode == 0, $"{result.Stdout}\n{result.Stderr}");
            using var document = JsonDocument.Parse(result.Stdout);
            Assert.True(document.RootElement.GetProperty("success").GetBoolean(), result.Stdout);
            if (arguments is ["session", "close", ..] && document.RootElement.TryGetProperty("warnings", out var warnings)
                && Record.Exception(() => Assert.Empty(warnings.EnumerateArray())) is { } warning)
                failures.Add(warning);
            return document.RootElement.TryGetProperty("data", out var data)
                ? data.Clone()
                : document.RootElement.Clone();
        }
    }

    private static ExcelNativeProcessObserver CaptureProcess(JsonElement result)
    {
        var process = result.GetProperty("excelProcess");
        Assert.Equal("confirmed", process.GetProperty("status").GetString());
        return ExcelNativeProcessObserver.Capture(ReadIdentity(process));
    }

    private static ExcelProcessIdentity ReadIdentity(JsonElement result) =>
        new(result.GetProperty("processId").GetInt32(),
            long.Parse(result.GetProperty("startedAtUtcFileTime").GetString()!, System.Globalization.CultureInfo.InvariantCulture));

    private static void RequireCleanExit(ExcelNativeProcessObserver process)
    {
        Assert.True(SpinWait.SpinUntil(() => process.Observe().State != ExcelNativeProcessState.Alive,
            TimeSpan.FromSeconds(10)), $"The test-owned Excel process is still running: {process.Identity}.");
        var exit = process.Observe();
        Assert.Equal(ExcelNativeProcessState.Exited, exit.State);
        Assert.Equal(0u, exit.ExitCode);
        Assert.Null(exit.NativeError);
    }

    [DllImport("user32.dll")]
    private static extern nint GetAncestor(nint window, uint flags);

    [DllImport("ntdll.dll")]
    private static extern int NtSuspendProcess(IntPtr processHandle);

    [DllImport("ntdll.dll")]
    private static extern int NtResumeProcess(IntPtr processHandle);
}
