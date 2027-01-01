using System.Collections.Concurrent;
using Sbroenne.ExcelMcp.ComInterop;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.Json;
using Microsoft.Extensions.Logging.Abstractions;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Commands;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Service.Rpc;
using Sbroenne.ExcelMcp.Service.Workers;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Service.Tests;

[Trait("Layer", "Service")]
[Trait("Category", "Integration")]
[Trait("Feature", "ServiceDaemon")]
[Trait("RequiresExcel", "false")]
[Trait("Speed", "Medium")]
public sealed partial class SessionCloseRegressionTests
{
    [Theory]
    [InlineData(0)]
    [InlineData(42)]
    [InlineData(null)]
    public async Task Close_ReconciledNativeExitDoesNotConfirmAnAbnormalClose(int? exitCode)
    {
        using var service = new ExcelMcpService();
        const string sessionId = "exited-before-close";
        var identity = new ExcelProcessIdentity(1234, 5678);
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            IsAlive = false,
            TeardownConfirmed = true,
            ProcessObservation = new(identity, ExcelNativeProcessState.Exited, (uint?)exitCode, null)
        };
        RegisterSession(service, sessionId, batch, addKnownSessionId: true);

        var response = await CloseSessionAsync(service, sessionId);

        if (exitCode == 0)
        {
            Assert.True(response.Success, response.ErrorMessage);
            Assert.True((await CloseSessionAsync(service, sessionId)).Success);
        }
        else
        {
            Assert.False(response.Success);
            Assert.Equal("ExcelProcessDied", response.ErrorCategory);
            Assert.Equal(sessionId, response.SessionId);
            using var partial = JsonDocument.Parse(response.PartialState!);
            Assert.Equal("unknown", partial.RootElement.GetProperty("outcome").GetString());
            var observed = partial.RootElement.GetProperty("diagnostics").GetProperty("nativeProcess");
            Assert.Equal(identity.ProcessId, observed.GetProperty("processId").GetInt32());
            Assert.Equal("5678", observed.GetProperty("startedAtUtcFileTime").GetString());
            Assert.Equal("Exited", observed.GetProperty("state").GetString());
            Assert.Equal(exitCode, observed.GetProperty("exitCode") is { ValueKind: JsonValueKind.Number } code
                ? code.GetInt32() : null);
            var retry = await CloseSessionAsync(service, sessionId);
            Assert.False(retry.Success);
            Assert.Equal("ExcelProcessDied", retry.ErrorCategory);
        }
        using var result = JsonDocument.Parse(response.Result!);
        Assert.Equal(JsonValueKind.Object, result.RootElement.GetProperty("closeTimingsMs").ValueKind);
        Assert.DoesNotContain(sessionId, GetSessionManager(service).ActiveSessionIds);
        Assert.Equal(0, batch.DisposeCalls);
        Assert.Equal(0, batch.RefreshProbeCalls);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Close_ExitObservedDuringSuccessfulTeardown_KeepsTheConfirmedReply(bool save)
    {
        using var service = new ExcelMcpService();
        const string sessionId = "exit-during-confirmed-close";
        var batch = new FakeBatch { WorkbookPath = CreateFakeWorkbookPath() };
        var saveCalls = 0;
        batch.BeforeSave = () => saveCalls++;
        batch.BeforeDispose = () =>
        {
            batch.IsAlive = false;
            batch.ProcessObservation = new(new ExcelProcessIdentity(1234, 5678),
                ExcelNativeProcessState.Exited, 42, null);
        };
        RegisterSession(service, sessionId, batch, addKnownSessionId: true);

        var close = await CloseSessionAsync(service, sessionId, save);

        Assert.True(close.Success, close.ErrorMessage);
        Assert.Null(close.PartialState);
        var outcome = close.ReadCommandResult("session.close", requestSessionId: sessionId, closeWithSave: save);
        Assert.True(outcome.Success);
        var warning = Assert.Single(outcome.Warnings!.AsArray());
        Assert.Equal("ExcelExitAbnormal", warning!["code"]!.GetValue<string>());
        Assert.Equal(42, warning["nativeProcess"]!["exitCode"]!.GetValue<int>());
        Assert.Equal("5678", warning["nativeProcess"]!["startedAtUtcFileTime"]!.GetValue<string>());
        Assert.DoesNotContain(sessionId, GetSessionManager(service).ActiveSessionIds);
        var retry = await CloseSessionAsync(service, sessionId, save);
        Assert.True(retry.Success, retry.ErrorMessage);
        using var replay = JsonDocument.Parse(retry.Result!);
        Assert.Equal(save, replay.RootElement.GetProperty("saved").GetBoolean());
        Assert.Equal(save ? 1 : 0, saveCalls);
        Assert.Equal(1, batch.DisposeCalls);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task Close_IndeterminateObserverWarnsOnlyWhenOwnedExitWasConfirmed(bool save, bool exitConfirmed)
    {
        using var service = new ExcelMcpService();
        const string sessionId = "indeterminate-observer";
        var batch = new FakeBatch { WorkbookPath = CreateFakeWorkbookPath() };
        var saveCalls = 0;
        batch.BeforeSave = () => saveCalls++;
        batch.BeforeDispose = () =>
        {
            // Both a handover and an unreadable final sample can leave the observer indeterminate.
            batch.IsAlive = !exitConfirmed;
            batch.OwnedProcessExitConfirmed = exitConfirmed;
            batch.ProcessObservation = new(new ExcelProcessIdentity(1234, 5678),
                ExcelNativeProcessState.Indeterminate, null, 6);
        };
        RegisterSession(service, sessionId, batch, addKnownSessionId: true);

        var close = await CloseSessionAsync(service, sessionId, save);
        var outcome = close.ReadCommandResult("session.close", requestSessionId: sessionId, closeWithSave: save);

        Assert.True(outcome.Success, close.ErrorMessage);
        Assert.Null(outcome.PartialState);
        Assert.Equal(save, outcome.Data?["saved"]?.GetValue<bool>() == true);
        Assert.Equal(save ? 1 : 0, saveCalls);
        Assert.Equal(1, batch.DisposeCalls);
        Assert.DoesNotContain(sessionId, GetSessionManager(service).ActiveSessionIds);
        AssertUnverifiedExitOrHandover(outcome, exitConfirmed);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Transfer_IndeterminateObserverWarnsOnlyWhenOwnedExitWasConfirmed(bool exitConfirmed)
    {
        const string result = """{"success":true,"targetFile":"copy.xlsx","targetSheetName":"Data (2)"}""";
        var response = ExcelMcpService.WithExitObservation(result, new(new ExcelProcessIdentity(1234, 5678),
            ExcelNativeProcessState.Indeterminate, null, 6), exitConfirmed);
        var outcome = response.ReadCommandResult("sheet.copy-to-file");

        Assert.True(outcome.Success);
        Assert.Equal("copy.xlsx", outcome.Data!["targetFile"]!.GetValue<string>());
        Assert.Equal("Data (2)", outcome.Data["targetSheetName"]!.GetValue<string>());
        AssertUnverifiedExitOrHandover(outcome, exitConfirmed);
    }

    private static void AssertUnverifiedExitOrHandover(ResultJson outcome, bool exitConfirmed)
    {
        if (!exitConfirmed)
        {
            Assert.Null(outcome.Warnings);
            return;
        }

        Assert.NotNull(outcome.Warnings);
        var warning = Assert.Single(outcome.Warnings.AsArray())!;
        Assert.Equal("ExcelExitUnverified", warning["code"]!.GetValue<string>());
        Assert.DoesNotContain("validation", warning["message"]!.GetValue<string>(), StringComparison.OrdinalIgnoreCase);
        var process = warning["nativeProcess"]!;
        Assert.Equal(1234, process["processId"]!.GetValue<int>());
        Assert.Equal("5678", process["startedAtUtcFileTime"]!.GetValue<string>());
        Assert.Equal(6, process["nativeError"]!.GetValue<int>());
        Assert.Null(process["exitCode"]);
    }

    [Theory]
    [InlineData(0, null)]
    [InlineData(-1073741819, "ExcelExitAbnormal")]
    [InlineData(null, "ExcelExitUnverified")]
    public void FileTest_SeparatesOpenResultFromNativeExit(int? code, string? expected)
    {
        const string result = """{"canOpen":true,"excelProcessExited":true}""";
        var response = ExcelMcpService.WithExitObservation(result, new(new ExcelProcessIdentity(1234, 5678),
            ExcelNativeProcessState.Exited, unchecked((uint?)code), null), exitConfirmed: true, isValidation: true);
        var outcome = response.ReadCommandResult("session.test");
        Assert.True(outcome.Success);
        Assert.True(outcome.Data!["canOpen"]!.GetValue<bool>());
        var exit = outcome.Data["nativeExit"]!;
        Assert.Equal(1234, exit["processId"]!.GetValue<int>());
        Assert.Equal("5678", exit["startedAtUtcFileTime"]!.GetValue<string>());
        Assert.Equal(unchecked((uint?)code), exit["exitCode"]?.GetValue<uint>());
        if (expected is null)
            Assert.Null(outcome.Warnings);
        else
        {
            var warning = Assert.Single(outcome.Warnings!.AsArray());
            Assert.Equal(expected, warning!["code"]!.GetValue<string>());
            Assert.Equal(exit.ToJsonString(), warning["nativeProcess"]!.ToJsonString());
        }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void FileTest_SeparatesHandoverFromAnUnverifiedExitCode(bool confirmedExit, bool hasObserver)
    {
        var result = JsonSerializer.Serialize(new { canOpen = true, excelProcessExited = confirmedExit });
        var response = ExcelMcpService.WithExitObservation(result,
            hasObserver ? new(new ExcelProcessIdentity(1234, 5678), ExcelNativeProcessState.Indeterminate, null, 6) : null,
            exitConfirmed: confirmedExit, isValidation: true);
        var outcome = response.ReadCommandResult("session.test");
        Assert.True(outcome.Success);
        Assert.Equal(confirmedExit, outcome.Data!["excelProcessExited"]!.GetValue<bool>());
        if (confirmedExit)
        {
            var warning = Assert.Single(outcome.Warnings!.AsArray());
            Assert.Equal("ExcelExitUnverified", warning!["code"]!.GetValue<string>());
            Assert.Equal(hasObserver ? "Indeterminate" : null, outcome.Data["nativeExit"]?["state"]?.GetValue<string>());
            Assert.Null(outcome.Data["nativeExit"]?["exitCode"]);
        }
        else
        {
            Assert.Null(outcome.Warnings);
            Assert.Null(outcome.Data["nativeExit"]);
        }
    }

    [Theory]
    [InlineData(0, null)]
    [InlineData(-1073741819, "ExcelExitAbnormal")]
    [InlineData(null, "ExcelExitUnverified")]
    public void Transfer_ExitDiagnosticDoesNotOverwriteTheConfirmedCopyOrExistingWarnings(int? code, string? expected)
    {
        const string result = """{"success":true,"targetFile":"copy.xlsx","targetSheetName":"Data (2)","warnings":[{"code":"Original"}]}""";
        var response = ExcelMcpService.WithExitObservation(result, new(new ExcelProcessIdentity(1234, 5678),
            ExcelNativeProcessState.Exited, unchecked((uint?)code), null));
        var outcome = response.ReadCommandResult("sheet.copy-to-file");
        Assert.True(outcome.Success);
        Assert.Equal("Data (2)", outcome.Data!["targetSheetName"]!.GetValue<string>());
        var warnings = outcome.Warnings!.AsArray();
        Assert.Equal("Original", warnings[0]!["code"]!.GetValue<string>());
        Assert.Equal(expected is null ? 1 : 2, warnings.Count);
        if (expected is not null)
        {
            var diagnostic = warnings[1]!;
            Assert.Equal(expected, diagnostic["code"]!.GetValue<string>());
            Assert.Equal(code.HasValue ? "0xC0000005" : null, diagnostic["nativeProcess"]!["exitCodeHex"]?.GetValue<string>());
        }
    }

    [Theory]
    [InlineData("save")]
    [InlineData("close")]
    [InlineData("disconnect")]
    public async Task CloseWithSave_FailureReportsOnlyACompletedInitialSave(string failingPhase)
    {
        using var service = new ExcelMcpService();
        const string sessionId = "save-then-close-failure";
        var batch = new FakeBatch { WorkbookPath = CreateFakeWorkbookPath() };
        if (failingPhase == "save")
            batch.SaveException = new IOException("Initial save failed.");
        else if (failingPhase == "disconnect")
            batch.DisposeException = Marshal.GetExceptionForHR(unchecked((int)0x800706BE), new IntPtr(-1));
        else
            batch.DisposeException = new IOException("Close failed after initial save.");
        RegisterSession(service, sessionId, batch, addKnownSessionId: true);

        try
        {
            var close = await CloseSessionAsync(service, sessionId, save: true);
            Assert.False(close.Success);
            Assert.Same(batch, service.SessionManager.GetSessionForDiagnostics(sessionId));
            if (failingPhase == "save")
            {
                Assert.Contains("Initial save failed.", close.ErrorMessage, StringComparison.Ordinal);
                Assert.DoesNotContain("initialSaveConfirmed", close.PartialState ?? "", StringComparison.Ordinal);
                Assert.Equal(0, batch.DisposeCalls);
                return;
            }

            Assert.Equal(1, batch.DisposeCalls);
            using var partial = JsonDocument.Parse(close.PartialState!);
            Assert.True(partial.RootElement.GetProperty("initialSaveConfirmed").GetBoolean());
            Assert.False(partial.RootElement.TryGetProperty("saved", out _));
            if (failingPhase == "disconnect")
            {
                Assert.Equal("ExcelDisconnected", close.ErrorCategory);
                Assert.Equal("0x800706BE", close.HResult);
                Assert.Equal("unknown", partial.RootElement.GetProperty("outcome").GetString());
            }
            else
            {
                Assert.Contains("Close failed after initial save.", close.ErrorMessage, StringComparison.Ordinal);
            }
        }
        finally
        {
            batch.DisposeException = null;
        }
    }

    [Fact(Timeout = 15000)]
    public async Task WorkerMonitor_RetainsSessionPublishedDuringControllerExit()
    {
        var directory = Directory.CreateTempSubdirectory("excelmcp-worker-controller-exit-");
        var registry = new WorkerRegistry(directory.FullName);
        var workerIdentity = WorkerProcess.Current;
        // A different start time makes this controller identity stale while still
        // letting the existing liveness hook control the interleaving.
        var controller = workerIdentity with { StartedAtUtcFileTime = workerIdentity.StartedAtUtcFileTime - 1 };
        var registration = new WorkerRegistration($"excelmcp-worker-{Guid.NewGuid():N}", workerIdentity,
            controller, "generation", WorkerRegistry.Build, null);
        using var service = new ExcelMcpService();
        using var host = new ExcelWorkerHost(registration, service, registry);
        var batch = new FakeBatch { WorkbookPath = CreateFakeWorkbookPath() };
        const string sessionId = "published-during-controller-exit";
        var nextMonitorTick = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        int livenessChecks = 0;
        WorkerProcess.BeforeIdentityReadForTests = process =>
        {
            if (process.Id != controller.ProcessId)
                return;
            switch (Interlocked.Increment(ref livenessChecks))
            {
                case 2:
                    RegisterSession(service, sessionId, batch, addKnownSessionId: true);
                    break;
                case 3:
                    nextMonitorTick.TrySetResult();
                    break;
            }
        };

        var run = host.RunAsync();
        var primary = await Record.ExceptionAsync(async () =>
        {
            var completed = await Task.WhenAny(nextMonitorTick.Task, run).WaitAsync(TimeSpan.FromSeconds(8));
            Assert.Same(nextMonitorTick.Task, completed);
            Assert.False(run.IsCompleted);
            Assert.Same(batch, service.SessionManager.GetSession(sessionId));
            Assert.Equal(0, batch.DisposeCalls);
        });
        WorkerProcess.BeforeIdentityReadForTests = null;
        var cleanup = await Record.ExceptionAsync(async () =>
        {
            GetPrivateField<DaemonHost>(host, "_server").RequestShutdown();
            await run.WaitAsync(TimeSpan.FromSeconds(5));
            registry.Remove(registration.PipeName);
            directory.Delete();
        });
        if (primary is not null && cleanup is not null) throw new AggregateException(primary, cleanup);
        if (primary is not null || cleanup is not null)
            System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture((primary ?? cleanup)!).Throw();
    }

    [Theory(Timeout = 15000)]
    [InlineData((int)WorkbookRefreshState.DialogOpen, false)]
    [InlineData((int)WorkbookRefreshState.Refreshing, false)]
    [InlineData((int)WorkbookRefreshState.DialogOpen, true)]
    [InlineData((int)WorkbookRefreshState.Refreshing, true)]
    [InlineData((int)WorkbookRefreshState.Busy, true)]
    [InlineData((int)WorkbookRefreshState.Unknown, true)]
    [InlineData((int)WorkbookRefreshState.DialogOpen, true, true)]
    public async Task WorkerShutdown_ChecksLiveReadinessBeforeRetainingOrReleasing(
        int state, bool busyAtShutdown, bool probeFails = false)
    {
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            RefreshState = busyAtShutdown ? WorkbookRefreshState.Ready : (WorkbookRefreshState)state
        };
        var saveAttempts = 0;
        batch.BeforeSave = () => saveAttempts++;
        await WithShutdownControllerAsync(batch, async (controller, worker) =>
        {
            using var cached = JsonDocument.Parse(worker.Snapshot!.SessionList.Result!);
            var session = Assert.Single(cached.RootElement.GetProperty("sessions").EnumerateArray());
            Assert.Equal(!busyAtShutdown, session.GetProperty("operationPending").GetBoolean());
            batch.RefreshState = busyAtShutdown ? (WorkbookRefreshState)state : WorkbookRefreshState.Ready;
            if (probeFails)
                batch.BeforeRefreshProbe = () => throw new IOException("Synthetic status read failed.");
            var stop = await controller.ProcessAsync(new ServiceRequest { Command = "service.shutdown" });

            Assert.True(stop.Success, stop.ErrorMessage);
            Assert.Equal(busyAtShutdown, stop.PartialState is not null);
            Assert.Equal(0, saveAttempts);
            Assert.Equal(!busyAtShutdown, worker.Registration.ReleaseConfirmed);
            Assert.Equal(busyAtShutdown ? 0 : 1, batch.DisposeCalls);
            if (busyAtShutdown)
            {
                Assert.False(worker.Snapshot!.Releasing);
                if (probeFails)
                {
                    Assert.Contains("Synthetic status read failed.", stop.PartialState);
                    batch.BeforeRefreshProbe = null;
                }
                else if (batch.RefreshState == WorkbookRefreshState.DialogOpen)
                {
                    Assert.Contains(ExcelBusyException.DialogGuidance, stop.PartialState);
                    Assert.Contains("Readable dialog text is unavailable.", stop.PartialState);
                    var automatic = await controller.ShutdownAsync();
                    Assert.Contains("available for explicit reconnection", automatic);
                    Assert.DoesNotContain(ExcelBusyException.DialogGuidance, automatic);
                    Assert.DoesNotContain("Readable dialog text is unavailable.", automatic);
                }
                else
                {
                    Assert.Contains(batch.RefreshState switch
                    {
                        WorkbookRefreshState.Refreshing => "data refresh",
                        WorkbookRefreshState.Unknown => "readiness could not be confirmed",
                        _ => "Excel is busy"
                    }, stop.PartialState);
                }

                var retained = await worker.ExecuteAsync(new ServiceRequest { Command = "session.list" }, CancellationToken.None);
                Assert.True(retained.Success, retained.ErrorMessage);
                using var live = JsonDocument.Parse(retained.Result!);
                var row = Assert.Single(live.RootElement.GetProperty("sessions").EnumerateArray());
                Assert.Equal("selected", row.GetProperty("sessionId").GetString());
                Assert.Equal(batch.RefreshState.ToString(), row.GetProperty("excelState").GetString(), ignoreCase: true);
                Assert.False(row.GetProperty("canClose").GetBoolean());

                batch.RefreshState = WorkbookRefreshState.Ready;
                var retry = await worker.ReleaseAsync(CancellationToken.None);
                Assert.True(retry.Success, retry.ErrorMessage);
                Assert.True(worker.Registration.ReleaseConfirmed);
                Assert.Equal(1, batch.DisposeCalls);
                Assert.Equal(0, saveAttempts);
            }
        });
    }

    [Theory]
    [InlineData(0, null)]
    [InlineData(-1073740791, "ExcelExitAbnormal")]
    [InlineData(null, "ExcelExitUnverified")]
    [InlineData(null, null, true)]
    [InlineData(-1073740791, "ExcelExitAbnormal", false, true)]
    public async Task WorkerShutdown_ReportsExitCodeSeparatelyFromWorkerRelease(
        int? code, string? warning, bool keepOpen = false, bool removedByPoll = false)
    {
        var batch = new FakeBatch { WorkbookPath = CreateFakeWorkbookPath() };
        await WithShutdownControllerAsync(batch, async (controller, worker) =>
        {
            // Exercise the real worker status and release messages, but do not launch or terminate Excel.
            var excel = new ExcelProcessIdentity(int.MaxValue, 134432123456789012);
            try
            {
                SessionManager.TrackExcelProcess(excel);
                batch.BeforeDispose = () =>
                {
                    if (keepOpen)
                    {
                        SessionManager.PreserveExcelProcess(excel);
                        SessionManager.RecordExcelProcessObservation(new(excel, ExcelNativeProcessState.Alive, null, null));
                        return;
                    }
                    SessionManager.RecordExcelProcessObservation(new(excel, ExcelNativeProcessState.Exited, unchecked((uint?)code), null));
                    SessionManager.UntrackExcelProcess(excel);
                    // Reproduce the final state seen when polling has already retired this
                    // worker by the time the shutdown continuation applies its release reply.
                    if (removedByPoll)
                        Assert.True(GetPrivateField<ConcurrentDictionary<string, ExcelWorkerClient>>(controller, "_workers")
                            .TryRemove(worker.Registration.PipeName, out _));
                };
                var stop = await controller.ProcessAsync(new ServiceRequest { Command = "service.shutdown" });

                Assert.True(stop.Success, stop.ErrorMessage);
                Assert.True(worker.Registration.ReleaseConfirmed);
                Assert.Equal(keepOpen, worker.Registration.ExcelPreserved);
                Assert.Equal(1, batch.DisposeCalls);
                Assert.Empty(GetPrivateField<ConcurrentDictionary<string, ExcelWorkerClient>>(controller, "_workers"));
                Assert.Equal(stop.PartialState, await controller.ShutdownAsync());
                if (warning is null)
                    Assert.Null(stop.PartialState);
                else
                {
                    Assert.Contains(warning, stop.PartialState);
                    Assert.Contains("2147483647", stop.PartialState);
                    Assert.Contains("134432123456789012", stop.PartialState);
                    Assert.DoesNotContain("left open", stop.PartialState, StringComparison.OrdinalIgnoreCase);
                    if (code.HasValue)
                        Assert.Contains("0xC0000409", stop.PartialState);
                }
            }
            finally
            {
                SessionManager.UntrackExcelProcess(excel);
            }
        });
    }

    [Fact]
    public void WorkerShutdown_DoesNotAttributeAnEarlierExitToAReusedProcessId()
    {
        var excel = new ExcelProcessIdentity(42, 134432123456789012);
        var earlier = excel with { StartedAtUtcFileTime = excel.StartedAtUtcFileTime - 1 };
        var worker = WorkerProcess.Current;
        var owned = new WorkerRegistration("pipe", worker, worker, "generation", WorkerRegistry.Build, excel, OwnsExcel: true);
        var released = owned with
        {
            Excel = null,
            OwnsExcel = false,
            ReleaseConfirmed = true,
            ReleasedExcel = earlier,
            LastExcelObservation = new(earlier, ExcelNativeProcessState.Exited, 42, null)
        };
        Assert.Null(ExcelController.ShutdownExitWarning(owned, released));
        Assert.Null(ExcelController.ShutdownExitWarning(released, released));
        var exact = released with { ReleasedExcel = excel };
        Assert.Null(ExcelController.ShutdownExitWarning(owned with { OwnsExcel = false }, exact));
        Assert.Null(ExcelController.ShutdownExitWarning(owned, exact with { ReleaseConfirmed = false }));
        var warning = ExcelController.ShutdownExitWarning(owned, exact);
        Assert.Contains("ExcelExitUnverified", warning);
        Assert.DoesNotContain("0x0000002A", warning);
    }

    private static async Task WithShutdownControllerAsync(
        FakeBatch batch, Func<ExcelController, ExcelWorkerClient, Task> verify)
    {
        var directory = Directory.CreateTempSubdirectory("excelmcp-worker-shutdown-");
        var registry = new WorkerRegistry(directory.FullName);
        using var controller = new ExcelController(launcher: new ProductProcessLauncher(Environment.ProcessPath!, []), registry: registry);
        // Keep the worker's last published status unchanged until the shutdown request.
        await GetPrivateField<CancellationTokenSource>(controller, "_stop").CancelAsync();
        await GetPrivateField<Task>(controller, "_poll").WaitAsync(TimeSpan.FromSeconds(5));
        var identity = WorkerProcess.Current;
        var registration = new WorkerRegistration($"excelmcp-worker-{Guid.NewGuid():N}", identity, identity,
            GetPrivateField<string>(controller, "_generation"), WorkerRegistry.Build, Excel: null);
        using var service = new ExcelMcpService();
        RegisterSession(service, "selected", batch, addKnownSessionId: true);
        using var host = new ExcelWorkerHost(registration, service, registry);
        var run = host.RunAsync();
        try
        {
            var worker = new ExcelWorkerClient(registration, identity, registration.Generation);
            var initial = await worker.ExecuteAsync(new ServiceRequest { Command = "session.list" }, CancellationToken.None);
            Assert.True(initial.Success, initial.ErrorMessage);
            var workers = GetPrivateField<ConcurrentDictionary<string, ExcelWorkerClient>>(controller, "_workers");
            Assert.True(workers.TryAdd(registration.PipeName, worker));

            await verify(controller, worker);
        }
        finally
        {
            batch.BeforeRefreshProbe = null;
            batch.RefreshState = WorkbookRefreshState.Ready;
            GetPrivateField<DaemonHost>(host, "_server").RequestShutdown();
            await run.WaitAsync(TimeSpan.FromSeconds(5));
            registry.Remove(registration.PipeName);
            directory.Delete();
        }
    }

    [Fact]
    public async Task Shutdown_DialogDuringTeardownKeepsDetailsInExplicitResponseOnly()
    {
        using var service = new ExcelMcpService();
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            RefreshState = WorkbookRefreshState.DialogOpen
        };
        RegisterSession(service, "dialog", batch, addKnownSessionId: true);
        try
        {
            var stop = await service.ProcessAsync(new ServiceRequest { Command = "service.shutdown" });
            Assert.True(stop.Success, stop.ErrorMessage);
            Assert.Contains("Readable dialog text is unavailable.", stop.PartialState);
            var automatic = service.RequestShutdown();
            Assert.Contains(ExcelBusyException.DialogGuidance, automatic);
            Assert.DoesNotContain("Readable dialog text is unavailable.", automatic);
            Assert.Same(batch, service.SessionManager.GetSession("dialog"));
            Assert.Equal(0, batch.DisposeCalls);
        }
        finally
        {
            batch.RefreshState = WorkbookRefreshState.Ready;
            service.SessionManager.Dispose();
        }
    }

    [Fact(Timeout = 15000)]
    public Task WorkerRelease_DiscardsUnknownReadinessWhenInventoryChanges()
    {
        var batch = new FakeBatch { WorkbookPath = CreateFakeWorkbookPath() };
        return WithReleaseWorkerAsync(batch, ownsExcel: true, async (service, host, worker) =>
        {
            var attempts = 0;
            host.AfterOperationStatusCaptureForTests = () =>
            {
                if (++attempts == 1)
                {
                    // A change during the first scan invalidates its inconclusive answer.
                    RegisterSession(service, "second", new FakeBatch { WorkbookPath = CreateFakeWorkbookPath() },
                        addKnownSessionId: true);
                    batch.RefreshState = WorkbookRefreshState.Unknown;
                }
                else
                    batch.RefreshState = WorkbookRefreshState.Ready;
            };

            var response = await worker.ReleaseAsync(CancellationToken.None);
            Assert.Equal(2, attempts);
            Assert.True(response.Success, response.ErrorMessage);
            Assert.Null(response.PartialState);
            Assert.True(worker.Registration.ReleaseConfirmed);
            Assert.Equal(1, batch.DisposeCalls);
        });
    }

    [Theory(Timeout = 15000)]
    [InlineData(false)]
    [InlineData(true)]
    [InlineData(true, true)]
    public Task WorkerShutdown_UnconfirmedReleaseKeepsItsRecoveryRegistration(bool ownsExcel, bool lateDialog = false)
    {
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            DisposeException = new IOException("Synthetic Excel teardown remains unconfirmed.")
        };
        if (lateDialog)
        {
            batch.DisposeException = null;
            // The release preflight sees Ready. The dialog appears only inside teardown.
            batch.BeforeRefreshProbe = () =>
            {
                if (batch.RefreshProbeCalls > 0)
                    batch.RefreshState = WorkbookRefreshState.DialogOpen;
            };
        }
        return WithReleaseWorkerAsync(batch, ownsExcel, async (_, _, worker) =>
        {
            var details = new List<string>();
            var response = await worker.ReleaseAsync(CancellationToken.None, onDialog: details.Add);
            Assert.True(response.Success);
            Assert.False(worker.Registration.ReleaseConfirmed);
            if (lateDialog)
            {
                Assert.Contains(ExcelBusyException.DialogGuidance, response.PartialState);
                Assert.Contains("Readable dialog text is unavailable.", Assert.Single(details));
                Assert.DoesNotContain("Readable dialog text is unavailable.", response.PartialState);
                Assert.Equal(0, batch.DisposeCalls);
            }
            else
            {
                Assert.Empty(details);
                Assert.Contains("Synthetic Excel teardown remains unconfirmed.", response.PartialState);
                Assert.Equal(1, batch.DisposeCalls);
            }
        });
    }

    private static async Task WithReleaseWorkerAsync(
        FakeBatch batch, bool ownsExcel, Func<ExcelMcpService, ExcelWorkerHost, ExcelWorkerClient, Task> verify)
    {
        var directory = Directory.CreateTempSubdirectory("excelmcp-worker-release-");
        var registry = new WorkerRegistry(directory.FullName);
        var identity = WorkerProcess.Current;
        var registration = new WorkerRegistration($"excelmcp-worker-{Guid.NewGuid():N}", identity, identity,
            "generation", WorkerRegistry.Build, new ExcelProcessIdentity(identity.ProcessId, identity.StartedAtUtcFileTime),
            OwnsExcel: ownsExcel);
        using var service = new ExcelMcpService();
        RegisterSession(service, "retained", batch, addKnownSessionId: true);
        using var host = new ExcelWorkerHost(registration, service, registry);
        var run = host.RunAsync();
        try
        {
            var worker = new ExcelWorkerClient(registration, identity, registration.Generation);
            await verify(service, host, worker);
            await run.WaitAsync(TimeSpan.FromSeconds(5));

            if (!worker.Registration.ReleaseConfirmed)
            {
                Assert.Equal(registration, registry.Read(registration.PipeName));
                Assert.Equal(registration, Assert.Single(registry.Read()));
            }
        }
        finally
        {
            batch.BeforeRefreshProbe = null;
            batch.RefreshState = WorkbookRefreshState.Ready;
            GetPrivateField<DaemonHost>(host, "_server").RequestShutdown();
            await run.WaitAsync(TimeSpan.FromSeconds(5));
            registry.Remove(registration.PipeName);
            directory.Delete();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CompletionRecordingFailure_RetainsTheExactWorkbookResponse(bool completedSuccessfully)
    {
        var request = new ServiceRequest { Command = "session.close", SessionId = "target" };
        var response = new ServiceResponse
        {
            Success = completedSuccessfully,
            Command = request.Command,
            SessionId = request.SessionId,
            ErrorCategory = "ComInterop",
            ErrorMessage = "Original error",
            ExceptionType = nameof(COMException),
            HResult = "0x800A03EC",
            InnerError = "Original cause",
            PartialState = """{"retained":true}""",
            Result = """{"closeTimingsMs":{"save":31.25}}"""
        };
        var failed = response.WithCompletionFailure(request, new IOException("Ownership record is unavailable."));
        Assert.False(failed.Success);
        Assert.Equal("ServiceUnavailable", failed.ErrorCategory);
        Assert.Equal(nameof(IOException), failed.ExceptionType);
        Assert.Equal("IOException: Ownership record is unavailable.", failed.ErrorMessage);
        Assert.Equal(request.Command, failed.Command);
        Assert.Equal(request.SessionId, failed.SessionId);
        Assert.Equal(response.Result, failed.Result);
        using var state = JsonDocument.Parse(failed.PartialState!);
        Assert.Equal("completed", state.RootElement.GetProperty("outcome").GetString());
        Assert.True(JsonElement.DeepEquals(JsonSerializer.SerializeToElement(response, ServiceProtocol.JsonOptions),
            state.RootElement.GetProperty("response")));
    }

    [Fact]
    public async Task Close_SaveFailure_ReturnsTimingsAndRetainsOriginalFailure()
    {
        using var service = new ExcelMcpService();
        var cause = new InvalidOperationException("Original save failure.");
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            SaveException = cause,
            BeforeSave = () => Thread.Sleep(30)
        };
        const string sessionId = "failed-timed-close";
        RegisterSession(service, sessionId, batch, addKnownSessionId: true);
        var close = await service.ProcessAsync(new ServiceRequest
        {
            Command = "session.close",
            SessionId = sessionId,
            Args = """{"save":true}"""
        });
        Assert.False(close.Success);
        Assert.Equal("session.close", close.Command);
        Assert.Equal(sessionId, close.SessionId);
        Assert.Equal(nameof(InvalidOperationException), close.ExceptionType);
        Assert.Equal(cause.Message, close.InnerError);
        Assert.Contains(cause.Message, close.ErrorMessage, StringComparison.Ordinal);
        Assert.Same(batch, service.SessionManager.GetSession(sessionId));
        Assert.Equal(0, batch.DisposeCalls);
        using var result = JsonDocument.Parse(close.Result!);
        var timings = result.RootElement.GetProperty("closeTimingsMs");
        Assert.True(timings.GetProperty("save").GetDouble() >= 20);
        Assert.False(timings.TryGetProperty("session-teardown", out _));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Close_TimingsMergePreservesResponseAndSharedTransport(bool success)
    {
        var response = new ServiceResponse
        {
            Success = success,
            Command = "session.close",
            SessionId = "target",
            ErrorCategory = "ComInterop",
            ErrorMessage = "Original error",
            ExceptionType = nameof(COMException),
            HResult = "0x800A03EC",
            InnerError = "Original cause",
            PartialState = """{"retained":true}""",
            Result = """{"message":"Original result","closeTimingsMs":{"save":31.25}}"""
        };
        var measured = response.WithCloseTimings(new Dictionary<string, double> { ["worker-completion"] = 2.5 });
        var shared = Sbroenne.ExcelMcp.ComInterop.ServiceClient.ServiceProtocol.Deserialize<
            Sbroenne.ExcelMcp.ComInterop.ServiceClient.ServiceResponse>(ServiceProtocol.Serialize(measured))!;
        var restored = ServiceResponse.FromShared(shared);
        Assert.Equal(response.Success, restored.Success);
        Assert.Equal(response.Command, restored.Command);
        Assert.Equal(response.SessionId, restored.SessionId);
        Assert.Equal(response.ErrorCategory, restored.ErrorCategory);
        Assert.Equal(response.ErrorMessage, restored.ErrorMessage);
        Assert.Equal(response.ExceptionType, restored.ExceptionType);
        Assert.Equal(response.HResult, restored.HResult);
        Assert.Equal(response.InnerError, restored.InnerError);
        Assert.Equal(response.PartialState, restored.PartialState);
        using var result = JsonDocument.Parse(restored.Result!);
        Assert.Equal("Original result", result.RootElement.GetProperty("message").GetString());
        var timings = result.RootElement.GetProperty("closeTimingsMs");
        Assert.Equal(31.25, timings.GetProperty("save").GetDouble());
        Assert.Equal(2.5, timings.GetProperty("worker-completion").GetDouble());
    }

    [Fact]
    public void StartupMetadata_MissingSession_DoesNotClaimItRemainsOpen()
    {
        using var service = new ExcelMcpService();
        const string sessionId = "closed-before-metadata";
        var buildResponse = typeof(ExcelMcpService).GetMethod(
            "CreateSessionOpenResponse", BindingFlags.Instance | BindingFlags.NonPublic)!;

        var response = Assert.IsType<ServiceResponse>(
            buildResponse.Invoke(service, [sessionId, CreateFakeWorkbookPath(), "session.open"]));

        Assert.False(response.Success);
        Assert.Equal("SessionNotFound", response.ErrorCategory);
        Assert.DoesNotContain("remains open", response.ErrorMessage, StringComparison.Ordinal);
        Assert.Equal(0, service.SessionManager.ActiveSessionCount);
    }

    [Fact]
    public async Task StartupMetadata_ActiveRead_ShutdownLeavesSessionAndReports()
    {
        using var service = new ExcelMcpService();
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            BlockOperations = true,
            ExecuteException = new InvalidOperationException("Synthetic metadata read failure.")
        };
        const string sessionId = "metadata-in-progress";
        RegisterSession(service, sessionId, batch, addKnownSessionId: true);
        var buildResponse = typeof(ExcelMcpService).GetMethod(
            "CreateSessionOpenResponse", BindingFlags.Instance | BindingFlags.NonPublic)!;
        var metadata = Task.Run(() => buildResponse.Invoke(service, [sessionId, batch.WorkbookPath, "session.open"]));
        try
        {
            Assert.True(batch.OperationEntered.Wait(TimeSpan.FromSeconds(10)));
            var shutdown = await service.ProcessAsync(new ServiceRequest { Command = "service.shutdown" });
            Assert.True(shutdown.Success, shutdown.ErrorMessage);
            Assert.Contains("left as they are", shutdown.PartialState, StringComparison.Ordinal);
            Assert.Equal(0, batch.DisposeCalls);
            Assert.Same(batch, service.SessionManager.GetSession(sessionId));
        }
        finally
        {
            batch.ReleaseOperation.Set();
            await metadata.WaitAsync(TimeSpan.FromSeconds(10));
        }
        var response = Assert.IsType<ServiceResponse>(await metadata);
        Assert.False(response.Success);
        Assert.Equal(sessionId, response.SessionId);
        Assert.Equal(0, batch.DisposeCalls);
    }

    [Theory]
    [InlineData("session.open")]
    [InlineData("session.create")]
    public void StartupMetadataFailure_ReturnsRetainedSessionAndOriginalCause(string command)
    {
        using var service = new ExcelMcpService();
        var cause = Assert.IsType<COMException>(Marshal.GetExceptionForHR(unchecked((int)0x800A03EC)));
        var batch = new FakeBatch { WorkbookPath = CreateFakeWorkbookPath(), ExecuteException = cause };
        const string sessionId = "metadata-failure";
        RegisterSession(service, sessionId, batch, addKnownSessionId: true);
        var buildResponse = typeof(ExcelMcpService).GetMethod(
            "CreateSessionOpenResponse", BindingFlags.Instance | BindingFlags.NonPublic)!;

        var response = Assert.IsType<ServiceResponse>(
            buildResponse.Invoke(service, [sessionId, batch.WorkbookPath, command]));

        Assert.False(response.Success);
        Assert.Equal(command, response.Command);
        Assert.Equal(sessionId, response.SessionId);
        Assert.Equal("0x800A03EC", response.HResult);
        Assert.Contains(cause.Message, response.ErrorMessage, StringComparison.Ordinal);
        Assert.Equal(nameof(COMException), response.ExceptionType);
        Assert.Same(batch, service.SessionManager.GetSession(sessionId));
        Assert.Equal(0, batch.DisposeCalls);
    }

    [Fact]
    public async Task Shutdown_PreviousCloseFailed_DoesNotSavePartiallyClosedSession()
    {
        using var service = new ExcelMcpService();
        var saveCalls = 0;
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            BeforeSave = () => saveCalls++,
            DisposeException = new InvalidOperationException("Unconfirmed native teardown.")
        };
        RegisterSession(service, "partial-close", batch, addKnownSessionId: true);
        try
        {
            var close = await service.ProcessAsync(new ServiceRequest
            {
                Command = "session.close",
                SessionId = "partial-close",
                Args = """{"save":false}"""
            });
            Assert.False(close.Success);
            var shutdown = await service.ProcessAsync(new ServiceRequest { Command = "service.shutdown" });
            Assert.True(shutdown.Success, shutdown.ErrorMessage);
            Assert.Contains("Unconfirmed native teardown", shutdown.PartialState, StringComparison.Ordinal);
            Assert.Equal(0, saveCalls);
            Assert.Same(batch, service.SessionManager.GetSession("partial-close"));
            Assert.True(service.SessionManager.TryGetFilePath("partial-close", out var retainedPath));
            Assert.Equal(batch.WorkbookPath, retainedPath);
        }
        finally
        {
            batch.DisposeException = null;
        }
    }

    [Fact]
    public async Task Shutdown_DoesNotAttemptImplicitSave()
    {
        using var service = new ExcelMcpService();
        var saveCalls = 0;
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            BeforeSave = () => saveCalls++,
            SaveException = new InvalidOperationException("Save failed.")
        };
        RegisterSession(service, "save-failed", batch, addKnownSessionId: true);
        var response = await service.ProcessAsync(new ServiceRequest { Command = "service.shutdown" });
        Assert.True(response.Success, response.ErrorMessage);
        Assert.Equal(0, saveCalls);
        Assert.Equal(1, batch.DisposeCalls);
        Assert.Equal(0, service.SessionManager.ActiveSessionCount);
    }

    [Theory]
    [InlineData("rpc")]
    [InlineData("direct")]
    [InlineData("dispose")]
    public async Task Shutdown_BusyTeardownHResult_StopsAndReportsExcelLeftAsIs(string caller)
    {
        using var service = new ExcelMcpService();
        var comFailure = Assert.IsType<COMException>(Marshal.GetExceptionForHR(unchecked((int)0x800AC472)));
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            DisposeException = new ExcelBusyException("Excel is busy during shutdown.", comFailure)
        };
        const string session = "shutdown-busy";
        RegisterSession(service, session, batch, addKnownSessionId: true);
        var host = GetPrivateField<Sbroenne.ExcelMcp.Service.Rpc.DaemonHost>(service, "_daemonHost");
        var shutdown = GetPrivateField<CancellationTokenSource>(host, "_shutdownCts");
        string? report = null;
        if (caller == "rpc")
        {
            var response = await service.ProcessAsync(new ServiceRequest { Command = "service.shutdown" });
            Assert.True(response.Success, response.ErrorMessage);
            report = response.PartialState;
            var deadline = DateTime.UtcNow.AddSeconds(10);
            while (!shutdown.IsCancellationRequested && DateTime.UtcNow < deadline)
                await Task.Delay(25);
        }
        else if (caller == "direct")
        {
            report = service.RequestShutdown();
        }
        else
        {
            service.Dispose();
        }

        if (caller != "dispose")
        {
            Assert.NotNull(report);
            Assert.Contains("left as they are", report, StringComparison.Ordinal);
            Assert.Contains("Excel is busy during shutdown.", report, StringComparison.Ordinal);
        }
        Assert.Equal(1, batch.DisposeCalls);
        Assert.True(shutdown.IsCancellationRequested);
        var refused = await service.ProcessAsync(new ServiceRequest { Command = "session.list" });
        Assert.False(refused.Success);
        Assert.Equal("SessionUnavailable", refused.ErrorCategory);
        Assert.Contains("Nothing was changed", refused.ErrorMessage, StringComparison.Ordinal);
        batch.DisposeException = null;
    }

    [Fact]
    public async Task Shutdown_ConcurrentCaller_WaitsForFirstShutdownAndReceivesItsReport()
    {
        using var service = new ExcelMcpService();
        using var teardownEntered = new ManualResetEventSlim();
        using var releaseTeardown = new ManualResetEventSlim();
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            BeforeDispose = () =>
            {
                teardownEntered.Set();
                Assert.True(releaseTeardown.Wait(TimeSpan.FromSeconds(10)));
            },
            DisposeException = new TimeoutException("Excel did not confirm shutdown.")
        };
        RegisterSession(service, "concurrent-shutdown", batch, addKnownSessionId: true);
        var first = Task.Run(() => service.ProcessAsync(new ServiceRequest { Command = "service.shutdown" }));
        Task<ServiceResponse>? second = null;
        try
        {
            Assert.True(teardownEntered.Wait(TimeSpan.FromSeconds(10)));
            second = Task.Run(() => service.ProcessAsync(new ServiceRequest { Command = "service.shutdown" }));
            await Task.Delay(250);
            Assert.False(second.IsCompleted);
        }
        finally
        {
            releaseTeardown.Set();
        }

        var firstResponse = await first.WaitAsync(TimeSpan.FromSeconds(10));
        var secondResponse = await second!.WaitAsync(TimeSpan.FromSeconds(10));
        Assert.True(firstResponse.Success, firstResponse.ErrorMessage);
        Assert.True(secondResponse.Success, secondResponse.ErrorMessage);
        Assert.Contains("Excel did not confirm shutdown.", firstResponse.PartialState, StringComparison.Ordinal);
        Assert.Equal(firstResponse.PartialState, secondResponse.PartialState);
        Assert.Equal(firstResponse.PartialState, service.RequestShutdown());
        Assert.Equal(1, batch.DisposeCalls);
        batch.DisposeException = null;
    }

    [Theory]
    [InlineData("get-account-settings")]
    [InlineData("clear-account-hint")]
    [InlineData("set-account-settings")]
    public async Task ConnectionAccountSettings_RefreshStartsAfterPreflight_ReturnsBusy(string action)
    {
        using var service = new ExcelMcpService();
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            ExecuteException = Record.Exception(() =>
                typeof(ConnectionCommands).GetMethod(
                    "ValidateAccountSettingsConnectionReadiness",
                    BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [true]))
        };
        Assert.NotNull(batch.ExecuteException);
        const string session = "account-refresh-race";
        RegisterSession(service, session, batch, addKnownSessionId: true);
        var response = await service.ProcessAsync(new ServiceRequest
        {
            Command = "connection." + action,
            SessionId = session,
            Args = action == "set-account-settings"
                ? """{"connectionName":"Selected","accountHint":"Synthetic hint"}"""
                : """{"connectionName":"Selected"}"""
        });
        Assert.False(response.Success);
        Assert.Equal("Busy", response.ErrorCategory);
        Assert.True(batch.ExecuteCalls > 0);
        Assert.Equal(0, batch.DisposeCalls);
        Assert.Same(batch, service.SessionManager.GetSession(session));
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(4)]
    public async Task Shutdown_NonReadySession_StopsAndLeavesSessionAsIs(int state)
    {
        using var service = new ExcelMcpService();
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            RefreshState = (WorkbookRefreshState)state
        };
        const string session = "shutdown-busy";
        RegisterSession(service, session, batch, addKnownSessionId: true);
        try
        {
            var response = await service.ProcessAsync(new ServiceRequest { Command = "service.shutdown" });
            Assert.True(response.Success, response.ErrorMessage);
            Assert.Contains("left as they are", response.PartialState, StringComparison.Ordinal);
            Assert.Equal(0, batch.DisposeCalls);
            Assert.False((await service.ProcessAsync(new ServiceRequest { Command = "session.list" })).Success);
        }
        finally
        {
            batch.RefreshState = WorkbookRefreshState.Ready;
        }
    }

    [Theory]
    [InlineData("get-refresh-status", 2)]
    [InlineData("get-refresh-status", 3)]
    [InlineData("get-refresh-status", 4)]
    [InlineData("cancel-refresh", 2)]
    [InlineData("cancel-refresh", 3)]
    [InlineData("cancel-refresh", 4)]
    public async Task ConnectionRefreshControls_RejectUnavailableExcelBeforeQueuingCom(string action, int state)
    {
        using var service = new ExcelMcpService();
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            RefreshState = (WorkbookRefreshState)state
        };
        const string session = "refresh-controls-busy";
        RegisterSession(service, session, batch, addKnownSessionId: true);
        try
        {
            var response = await service.ProcessAsync(new ServiceRequest
            {
                Command = "connection." + action,
                SessionId = session,
                Args = """{"connectionName":"Selected"}"""
            });
            Assert.False(response.Success);
            Assert.Equal("Busy", response.ErrorCategory);
            Assert.Equal(0, batch.ExecuteCalls);
            Assert.Same(batch, service.SessionManager.GetSession(session));
        }
        finally
        {
            batch.RefreshState = WorkbookRefreshState.Ready;
        }
    }

    [Theory]
    [InlineData("get-account-settings", 1)]
    [InlineData("get-account-settings", 2)]
    [InlineData("get-account-settings", 3)]
    [InlineData("get-account-settings", 4)]
    [InlineData("clear-account-hint", 1)]
    [InlineData("clear-account-hint", 2)]
    [InlineData("clear-account-hint", 3)]
    [InlineData("clear-account-hint", 4)]
    [InlineData("set-account-settings", 1)]
    [InlineData("set-account-settings", 2)]
    [InlineData("set-account-settings", 3)]
    [InlineData("set-account-settings", 4)]
    public async Task ConnectionAccountSettings_RejectsNonReadyExcelBeforeQueuingCom(string action, int state)
    {
        using var service = new ExcelMcpService();
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            RefreshState = (WorkbookRefreshState)state
        };
        const string session = "account-settings-busy";
        RegisterSession(service, session, batch, addKnownSessionId: true);
        try
        {
            var response = await service.ProcessAsync(new ServiceRequest
            {
                Command = "connection." + action,
                SessionId = session,
                Args = """{"connectionName":"Selected"}"""
            });
            Assert.False(response.Success);
            Assert.Equal("Busy", response.ErrorCategory);
            Assert.Contains("account settings", response.ErrorMessage, StringComparison.Ordinal);
            Assert.Equal(0, batch.ExecuteCalls);
            Assert.Same(batch, GetSessionManager(service).GetSession(session));
        }
        finally
        {
            batch.RefreshState = WorkbookRefreshState.Ready;
        }
    }

    [Theory]
    [InlineData(false, 0)]
    [InlineData(true, 0)]
    [InlineData(false, 1)]
    [InlineData(true, 1)]
    public async Task DialogOpen_ReportsActionableStateAndRetainsSession(bool save, int activeOperations)
    {
        using var service = new ExcelMcpService();
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            RefreshState = WorkbookRefreshState.DialogOpen
        };
        const string sessionId = "dialog-open";
        RegisterSession(service, sessionId, batch, addKnownSessionId: true);
        var operationCounts = GetPrivateField<ConcurrentDictionary<string, int>>(
            GetSessionManager(service), "_activeOperationCounts");
        operationCounts[sessionId] = activeOperations;

        try
        {
            var list = await service.ProcessAsync(new ServiceRequest { Command = "session.list" });
            Assert.True(list.Success, list.ErrorMessage);
            using var json = JsonDocument.Parse(list.Result!);
            var session = Assert.Single(json.RootElement.GetProperty("sessions").EnumerateArray());
            Assert.Equal("dialogOpen", session.GetProperty("excelState").GetString());
            Assert.Equal("dialogOpen", session.GetProperty("blockingReason").GetString());
            Assert.Contains("Check the Excel window", session.GetProperty("blockingMessage").GetString(), StringComparison.Ordinal);
            Assert.Contains("respond there", session.GetProperty("blockingMessage").GetString(), StringComparison.Ordinal);
            Assert.True(session.GetProperty("operationPending").GetBoolean());
            Assert.Equal(activeOperations, session.GetProperty("activeOperations").GetInt32());
            Assert.False(session.GetProperty("canClose").GetBoolean());

            var closed = await service.ProcessAsync(new ServiceRequest
            {
                Command = "session.close",
                SessionId = sessionId,
                Args = JsonSerializer.Serialize(new { save }, ServiceProtocol.JsonOptions)
            });
            Assert.False(closed.Success);
            Assert.Equal("Busy", closed.ErrorCategory);
            Assert.Contains("dialog", closed.ErrorMessage, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Check the Excel window", closed.ErrorMessage, StringComparison.Ordinal);
            Assert.DoesNotContain("sign-in required", closed.ErrorMessage, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(0, batch.DisposeCalls);
            Assert.Same(batch, GetSessionManager(service).GetSession(sessionId));
        }
        finally
        {
            batch.RefreshState = WorkbookRefreshState.Ready;
            operationCounts[sessionId] = 0;
        }

        var readyList = await service.ProcessAsync(new ServiceRequest { Command = "session.list" });
        using var readyJson = JsonDocument.Parse(readyList.Result!);
        var readySession = Assert.Single(readyJson.RootElement.GetProperty("sessions").EnumerateArray());
        Assert.Equal("ready", readySession.GetProperty("excelState").GetString());
        Assert.False(readySession.GetProperty("operationPending").GetBoolean());
        Assert.True(readySession.GetProperty("canClose").GetBoolean());
        Assert.False(readySession.TryGetProperty("blockingReason", out _));
        Assert.False(readySession.TryGetProperty("blockingMessage", out _));
        var retried = await CloseSessionAsync(service, sessionId);
        Assert.True(retried.Success, retried.ErrorMessage);
        Assert.Equal(1, batch.DisposeCalls);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public async Task NativeRefreshWithoutTrackedOperation_PreventsCloseAndRetainsSession(int state)
    {
        using var service = new ExcelMcpService();
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            RefreshState = (WorkbookRefreshState)state
        };
        const string sessionId = "native-refresh";
        RegisterSession(service, sessionId, batch, addKnownSessionId: true);

        var list = await service.ProcessAsync(new ServiceRequest { Command = "session.list" });
        Assert.True(list.Success, list.ErrorMessage);
        using (var json = JsonDocument.Parse(list.Result!))
        {
            var session = Assert.Single(json.RootElement.GetProperty("sessions").EnumerateArray());
            Assert.Equal(0, session.GetProperty("activeOperations").GetInt32());
            Assert.False(session.GetProperty("canClose").GetBoolean());
            Assert.Equal(batch.RefreshState.ToString().ToLowerInvariant(), session.GetProperty("excelState").GetString());
            Assert.Contains("refresh", session.GetProperty("blockingReason").GetString(), StringComparison.OrdinalIgnoreCase);
        }
        var closed = await CloseSessionAsync(service, sessionId);
        Assert.False(closed.Success);
        Assert.Equal("Busy", closed.ErrorCategory);
        Assert.Contains("refresh", closed.ErrorMessage, StringComparison.OrdinalIgnoreCase);
        Assert.Same(batch, GetSessionManager(service).GetSession(sessionId));
        Assert.Equal(0, batch.DisposeCalls);

        batch.RefreshState = WorkbookRefreshState.Ready;
        var retried = await CloseSessionAsync(service, sessionId);
        Assert.True(retried.Success, retried.ErrorMessage);
        Assert.Equal(1, batch.DisposeCalls);
    }

    [Fact]
    public async Task SessionClose_MissingSessionReturnsStructuredError()
    {
        using var service = new ExcelMcpService();

        var response = await service.ProcessAsync(new ServiceRequest
        {
            Command = "session.close",
            SessionId = "missing-session",
            Args = """{"save":false}"""
        });

        Assert.False(response.Success);
        Assert.Equal("SessionNotFound", response.ErrorCategory);
        Assert.Equal("missing-session", response.SessionId);
        Assert.Contains("not found", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
    }

    [Fact(Timeout = 60000)]
    public async Task SessionClose_WhenDisposeFails_QuarantinesSessionAndRetryDoesNotReportAlreadyClosed()
    {
        using var service = new ExcelMcpService();
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            DisposeException = new InvalidOperationException(
                "Excel process 4321 did not exit and remains tracked for pipe cleanup")
        };
        const string sessionId = "dispose-failure-quarantine";
        RegisterSession(service, sessionId, batch, addKnownSessionId: true);

        var firstClose = await CloseSessionAsync(service, sessionId);

        Assert.False(firstClose.Success);
        Assert.NotNull(firstClose.ErrorMessage);
        Assert.Contains("Failed to dispose session", firstClose.ErrorMessage, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("remains tracked", firstClose.ErrorMessage, StringComparison.OrdinalIgnoreCase);

        var listAfterFailedClose = await service.ProcessAsync(new ServiceRequest { Command = "session.list" });
        Assert.True(listAfterFailedClose.Success);
        Assert.NotNull(listAfterFailedClose.Result);
        Assert.Contains(sessionId, listAfterFailedClose.Result, StringComparison.Ordinal);

        var quarantinedUse = await service.ProcessAsync(new ServiceRequest
        {
            Command = "sheet.list",
            SessionId = sessionId
        });
        Assert.False(quarantinedUse.Success);
        Assert.NotNull(quarantinedUse.ErrorMessage);
        Assert.Contains("quarantined", quarantinedUse.ErrorMessage, StringComparison.OrdinalIgnoreCase);

        var secondClose = await CloseSessionAsync(service, sessionId);

        Assert.False(secondClose.Success);
        var secondCloseText = (secondClose.ErrorMessage ?? string.Empty) + (secondClose.Result ?? string.Empty);
        Assert.DoesNotContain("already closed", secondCloseText, StringComparison.OrdinalIgnoreCase);

        try
        {
            var report = service.RequestShutdown();
            Assert.NotNull(report);
            Assert.Contains(sessionId, report, StringComparison.Ordinal);
            Assert.Contains("remains tracked", report, StringComparison.Ordinal);
            Assert.Same(batch, service.SessionManager.GetSession(sessionId));
            service.Dispose();
        }
        finally
        {
            batch.DisposeException = null;
        }
    }

    [Fact(Timeout = 60000)]
    public async Task SessionClose_DuringInFlightOperation_ReturnsBusyAndKeepsSessionUsable()
    {
        using var service = new ExcelMcpService();
        var batch = new FakeBatch
        {
            WorkbookPath = CreateFakeWorkbookPath(),
            BlockOperations = true
        };
        const string sessionId = "in-flight-close-race";
        RegisterSession(service, sessionId, batch, addKnownSessionId: true);

        var operationTask = Task.Run(() => service.ProcessAsync(new ServiceRequest
        {
            Command = "sheet.list",
            SessionId = sessionId
        }));
        Assert.True(
            batch.OperationEntered.Wait(TimeSpan.FromSeconds(5)),
            "The Service operation did not enter the registered batch.");

        ServiceResponse? operationResponse = null;
        try
        {
            var closeWhileBusy = await CloseSessionAsync(service, sessionId);

            Assert.False(closeWhileBusy.Success);
            Assert.NotNull(closeWhileBusy.ErrorMessage);
            Assert.Contains("operation(s) still running", closeWhileBusy.ErrorMessage, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Wait for all operations to complete", closeWhileBusy.ErrorMessage, StringComparison.OrdinalIgnoreCase);

            var listWhileBusy = await service.ProcessAsync(new ServiceRequest { Command = "session.list" });
            Assert.True(listWhileBusy.Success);
            Assert.NotNull(listWhileBusy.Result);
            using var listJson = JsonDocument.Parse(listWhileBusy.Result);
            var session = listJson.RootElement.GetProperty("sessions")
                .EnumerateArray()
                .Single(item => item.GetProperty("sessionId").GetString() == sessionId);
            Assert.Equal(1, session.GetProperty("activeOperations").GetInt32());
            Assert.False(session.GetProperty("canClose").GetBoolean());
        }
        finally
        {
            batch.ReleaseOperation.Set();
            operationResponse = await operationTask;
        }

        Assert.False(operationResponse.Success);
        Assert.Equal(nameof(NotSupportedException), operationResponse.ExceptionType);
        Assert.Contains("not supported", operationResponse.ErrorMessage, StringComparison.OrdinalIgnoreCase);

        var listAfterOperation = await service.ProcessAsync(new ServiceRequest { Command = "session.list" });
        Assert.True(listAfterOperation.Success, listAfterOperation.ErrorMessage);
        Assert.NotNull(listAfterOperation.Result);
        using (var listJson = JsonDocument.Parse(listAfterOperation.Result))
        {
            var session = listJson.RootElement.GetProperty("sessions")
                .EnumerateArray()
                .Single(item => item.GetProperty("sessionId").GetString() == sessionId);
            Assert.Equal(0, session.GetProperty("activeOperations").GetInt32());
            Assert.True(session.GetProperty("canClose").GetBoolean());
        }

        var finalClose = await CloseSessionAsync(service, sessionId);
        Assert.True(finalClose.Success);
    }

    private static string CreateFakeWorkbookPath()
    {
        return Path.Combine(Path.GetTempPath(), $"fake-batch-{Guid.NewGuid():N}.xlsx");
    }

    private static Task<ServiceResponse> CloseSessionAsync(
        ExcelMcpService service,
        string sessionId,
        bool save = false)
    {
        return service.ProcessAsync(new ServiceRequest
        {
            Command = "session.close",
            SessionId = sessionId,
            Args = JsonSerializer.Serialize(new { save }, ServiceProtocol.JsonOptions)
        });
    }

    private static void RegisterSession(ExcelMcpService service, string sessionId, FakeBatch batch, bool addKnownSessionId)
    {
        var sessionManager = GetSessionManager(service);
        var activeSessions = GetPrivateField<ConcurrentDictionary<string, IExcelBatch>>(sessionManager, "_activeSessions");
        var activeFilePaths = GetPrivateField<WorkbookPathReservations<string>>(sessionManager, "_activeFilePaths");
        var sessionFilePaths = GetPrivateField<ConcurrentDictionary<string, string>>(sessionManager, "_sessionFilePaths");
        var activeOperationCounts = GetPrivateField<ConcurrentDictionary<string, int>>(sessionManager, "_activeOperationCounts");
        var showExcelFlags = GetPrivateField<ConcurrentDictionary<string, bool>>(sessionManager, "_showExcelFlags");
        var sessionOrigins = GetPrivateField<ConcurrentDictionary<string, SessionOrigin>>(sessionManager, "_sessionOrigins");
        var sessionCreatedAt = GetPrivateField<ConcurrentDictionary<string, DateTime>>(sessionManager, "_sessionCreatedAt");

        var normalizedPath = Path.GetFullPath(batch.WorkbookPath);
        activeSessions[sessionId] = batch;
        activeFilePaths[normalizedPath] = sessionId;
        sessionFilePaths[sessionId] = normalizedPath;
        activeOperationCounts[sessionId] = 0;
        showExcelFlags[sessionId] = false;
        sessionOrigins[sessionId] = SessionOrigin.CLI;
        sessionCreatedAt[sessionId] = DateTime.UtcNow;

        if (addKnownSessionId)
        {
            var knownSessionIds = GetPrivateField<ConcurrentDictionary<string, byte>>(service, "_knownSessionIds");
            knownSessionIds[sessionId] = 0;
        }
    }

    private static SessionManager GetSessionManager(ExcelMcpService service)
    {
        return GetPrivateField<SessionManager>(service, "_sessionManager");
    }

    private static T GetPrivateField<T>(object instance, string fieldName)
    {
        var field = instance.GetType().GetField(fieldName, BindingFlags.Instance | BindingFlags.NonPublic);
        Assert.NotNull(field);
        return (T)field!.GetValue(instance)!;
    }

    private sealed class FakeBatch : IExcelBatch, IExcelBatchRefreshState, IExcelBatchTeardownState, IExcelBatchProcessObservation
    {
        public WorkbookRefreshState RefreshState { get; set; } = WorkbookRefreshState.Ready;
        public int RefreshProbeCalls { get; private set; }
        public Action? BeforeRefreshProbe { get; set; }
        public WorkbookRefreshState GetRefreshState()
        {
            BeforeRefreshProbe?.Invoke();
            RefreshProbeCalls++;
            return RefreshState;
        }
        public string WorkbookPath { get; init; } = string.Empty;
        public Microsoft.Extensions.Logging.ILogger Logger { get; } = NullLogger.Instance;
        public IReadOnlyDictionary<string, Excel.Workbook> Workbooks { get; } = new Dictionary<string, Excel.Workbook>();
        public bool HasTimedOutOperation => false;
        public int? ExcelProcessId => 1234;
        public TimeSpan OperationTimeout => TimeSpan.FromSeconds(5);
        public bool IsExcelVisible => false;
        public Exception? DisposeException { get; set; }
        public Exception? ExecuteException { get; init; }
        public Action? BeforeSave { get; set; }
        public Action? BeforeDispose { get; set; }
        public Exception? SaveException { get; set; }
        public bool IsAlive { get; set; } = true;
        public bool TeardownConfirmed { get; set; }
        public bool OwnedProcessExitConfirmed { get; set; }
        public ExcelNativeProcessObservation? ProcessObservation { get; set; }
        public int DisposeCalls { get; private set; }
        public int ExecuteCalls { get; private set; }
        public bool BlockOperations { get; init; }
        public ManualResetEventSlim OperationEntered { get; } = new();
        public ManualResetEventSlim ReleaseOperation { get; } = new();

        public Excel.Workbook GetWorkbook(string filePath) => throw new NotSupportedException();

        public void UpdateWorkbookPath(string workbookPath) => throw new NotSupportedException();

        public void Execute(Action<ExcelContext, CancellationToken> operation, CancellationToken cancellationToken = default)
        {
            ExecuteCalls++;
            WaitForRelease(cancellationToken);
            if (ExecuteException != null) throw ExecuteException;
            throw new NotSupportedException();
        }

        public T Execute<T>(Func<ExcelContext, CancellationToken, T> operation, CancellationToken cancellationToken = default)
        {
            ExecuteCalls++;
            WaitForRelease(cancellationToken);
            if (ExecuteException != null) throw ExecuteException;
            throw new NotSupportedException();
        }

        public void Save(CancellationToken cancellationToken = default)
        {
            BeforeSave?.Invoke();
            ExcelBusyException.ThrowIfNotReady(RefreshState, "save");
            if (SaveException != null) throw SaveException;
        }

        public bool IsExcelProcessAlive() => IsAlive;

        public bool TryConfirmOwnedProcessTeardown() => TeardownConfirmed;

        public bool TryConfirmOwnedProcessTeardownFromStatus() => TeardownConfirmed;

        public void Dispose()
        {
            BeforeDispose?.Invoke();
            DisposeCalls++;
            ReleaseOperation.Set();
            if (DisposeException != null)
            {
                throw DisposeException;
            }
        }

        private void WaitForRelease(CancellationToken cancellationToken)
        {
            if (!BlockOperations)
            {
                return;
            }

            OperationEntered.Set();
            ReleaseOperation.Wait(cancellationToken);
        }
    }
}
