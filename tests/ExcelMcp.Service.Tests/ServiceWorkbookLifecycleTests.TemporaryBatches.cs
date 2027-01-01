using System.Collections.Concurrent;
using System.Diagnostics;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Text.Json;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Service.Workers;
using Sbroenne.ExcelMcp.Tests.Shared;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Service.Tests;

public sealed partial class ServiceWorkbookLifecycleTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task TemporaryBatch_PartialClose_SavesSurvivingDestination(bool saveOnClose)
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var (source, target, sourceBytes, retained) = await PrepareRetainedMoveAsync(service, directory, sessions);
            var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(retained));
            batch.Execute((context, _) =>
            {
                Excel.AppEvents_WorkbookBeforeCloseEventHandler? cancelOnce = null;
                cancelOnce = (Excel.Workbook workbook, ref bool cancel) =>
                {
                    if (!string.Equals(workbook.FullName, target, StringComparison.OrdinalIgnoreCase))
                        return;
                    cancel = true;
                    context.App.WorkbookBeforeClose -= cancelOnce;
                };
                context.App.WorkbookBeforeClose += cancelOnce;
            });

            // Excel discards the source edit, then cancels closing the dirty destination.
            var close = await service.ProcessAsync(new ServiceRequest
            {
                Command = "session.close",
                SessionId = retained,
                Args = """{"save":false}"""
            });
            Assert.False(close.Success);
            Assert.Contains("did not close", close.ErrorMessage, StringComparison.OrdinalIgnoreCase);
            Assert.Same(batch, service.SessionManager.GetSession(retained));
            Assert.Equal(target, Assert.Single(service.SessionManager.GetOwnedFilePaths(retained)));
            batch.Execute((context, _) =>
            {
                Assert.Equal(target, context.Book.FullName);
                Assert.False(context.Book.Saved);
            });

            if (!saveOnClose)
                RequireSuccess(await service.ProcessAsync(new ServiceRequest { Command = "session.save", SessionId = retained }));
            await CloseSessionAsync(service, retained, save: saveOnClose);
            Assert.Empty(service.SessionManager.ActiveSessionIds);
            Assert.Equal(sourceBytes, File.ReadAllBytes(source));
            var reopened = await OpenSessionAsync(service, target);
            sessions[reopened] = 0;
            Assert.Equal("Original target", await ReadMarkerAsync(service, reopened));
            Assert.Equal("Moved marker", await ReadMarkerAsync(service, reopened, "Transferred"));
            await CloseSessionAsync(service, reopened, save: false);
        });
    }

    private static async Task<(string Source, string Target, byte[] SourceBytes, string SessionId)> PrepareRetainedMoveAsync(
        ExcelMcpService service, string directory, ConcurrentDictionary<string, byte> sessions)
    {
        var source = Path.Join(directory, "source.xlsx");
        var target = Path.Join(Directory.CreateDirectory(Path.Join(directory, "other")).FullName, "target.xlsx");
        var session = await CreateSessionAsync(service, source);
        sessions[session] = 0;
        await CreateSheetAsync(service, session, "Transferred");
        await WriteWorkflowValuesAsync(service, session, "Transferred", "Moved marker", 1);
        await CloseSessionAsync(service, session, save: true);
        var sourceBytes = File.ReadAllBytes(source);
        session = await CreateSessionAsync(service, target);
        sessions[session] = 0;
        await WriteMarkerAsync(service, session, "Original target");
        await CloseSessionAsync(service, session, save: true);

        ServiceResponse move;
        var previousHook = ExcelShutdownService.BeforeSaveHookForTests;
        try
        {
            ExcelShutdownService.BeforeSaveHookForTests = () =>
                throw new InvalidOperationException("Simulated destination save failure.");
            move = await service.ProcessAsync(new ServiceRequest
            {
                Command = "sheet.move-to-file",
                Args = JsonSerializer.Serialize(new { sourceFile = source, targetFile = target, sourceSheet = "Transferred" })
            });
        }
        finally
        {
            ExcelShutdownService.BeforeSaveHookForTests = previousHook;
        }
        var retained = Assert.Single(service.SessionManager.ActiveSessionIds);
        sessions[retained] = 0;
        Assert.False(move.Success);
        Assert.Equal(retained, move.SessionId);
        Assert.Contains("target save was not confirmed", move.ErrorMessage, StringComparison.Ordinal);
        return (source, target, sourceBytes, retained);
    }

    [Theory]
    [InlineData("session.save")]
    [InlineData("session.close")]
    public async Task TemporaryBatch_BusySourceReportsConfirmedTargetAndDoesNotSaveItAgain(string command)
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var (source, target, sourceBytes, retained) = await PrepareRetainedMoveAsync(service, directory, sessions);
            var targetBytes = ReadSharedWorkbookBytes(target);
            var request = new ServiceRequest
            {
                Command = command,
                SessionId = retained,
                Args = command == "session.close" ? """{"save":true}""" : "{}"
            };
            await WhileSaveFolderBusyAsync(target, async () =>
            {
                var first = await service.ProcessAsync(request);
                Assert.False(first.Success);
                Assert.Equal("Busy", first.ErrorCategory);
                Assert.DoesNotContain("confirmed the target save", first.ErrorMessage, StringComparison.OrdinalIgnoreCase);
                Assert.Equal(targetBytes, ReadSharedWorkbookBytes(target));
                Assert.Equal(sourceBytes, ReadSharedWorkbookBytes(source));
            });

            await WhileSaveFolderBusyAsync(source, async () =>
            {
                var second = await service.ProcessAsync(request);
                Assert.False(second.Success);
                Assert.Equal("Busy", second.ErrorCategory);
                Assert.Equal(retained, Assert.Single(service.SessionManager.ActiveSessionIds));
                Assert.NotEqual(targetBytes, ReadSharedWorkbookBytes(target));
                Assert.Equal(sourceBytes, ReadSharedWorkbookBytes(source));
                Assert.Contains("confirmed the target save", second.ErrorMessage, StringComparison.OrdinalIgnoreCase);
                Assert.Contains("source save was not confirmed", second.ErrorMessage, StringComparison.OrdinalIgnoreCase);
                Assert.Contains("folder", second.ErrorMessage, StringComparison.OrdinalIgnoreCase);
                using var state = JsonDocument.Parse(Assert.IsType<string>(second.PartialState));
                Assert.True(state.RootElement.GetProperty("targetSaveConfirmed").GetBoolean());
            });

            // Only the source should still require a write.
            var confirmed = ReadSharedWorkbookBytes(target);
            await WhileSaveFolderBusyAsync(target, async () =>
                RequireSuccess(await service.ProcessAsync(new ServiceRequest { Command = "session.save", SessionId = retained })));
            await CloseSessionAsync(service, retained, save: false);
            Assert.Equal(confirmed, File.ReadAllBytes(target));
            Assert.NotEqual(sourceBytes, File.ReadAllBytes(source));
            var reopened = await OpenSessionAsync(service, source);
            sessions[reopened] = 0;
            await AssertTransferSourceAsync(service, reopened, movedSheet: "Transferred");
            await CloseSessionAsync(service, reopened, save: false);
            reopened = await OpenSessionAsync(service, target);
            sessions[reopened] = 0;
            Assert.Equal("Moved marker", await ReadMarkerAsync(service, reopened, "Transferred"));
            await CloseSessionAsync(service, reopened, save: false);
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task TemporaryBatch_RedirectedTargetSave_DoesNotPersistSourceDeletion(bool dirtyAfterRedirect)
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var (source, target, sourceBytes, retained) = await PrepareRetainedMoveAsync(service, directory, sessions);
            var redirected = Path.Join(directory, "redirected.xlsx");
            var targetBytes = ReadSharedWorkbookBytes(target);
            var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(retained));
            var redirectedWrites = 0;
            string? observedName = null;
            batch.Execute((context, _) =>
            {
                Excel.AppEvents_WorkbookAfterSaveEventHandler? redirect = null;
                redirect = (Excel.Workbook saving, bool success) =>
                {
                    if (!success || !string.Equals(saving.FullName, target, StringComparison.OrdinalIgnoreCase))
                        return;
                    context.App.WorkbookAfterSave -= redirect;
                    saving.SaveAs(redirected, FileFormat: Excel.XlFileFormat.xlOpenXMLWorkbook);
                    observedName = Path.GetFileName(saving.FullName);
                    if (dirtyAfterRedirect)
                        saving.Saved = false;
                    redirectedWrites++;
                };
                context.App.WorkbookAfterSave += redirect;
            });

            var response = await service.ProcessAsync(new ServiceRequest { Command = "session.save", SessionId = retained });
            Assert.Equal(1, redirectedWrites);
            Assert.Equal(Path.GetFileName(redirected), observedName);
            Assert.True(File.Exists(redirected));
            Assert.NotEqual(targetBytes, ReadSharedWorkbookBytes(target));
            Assert.True(sourceBytes.AsSpan().SequenceEqual(ReadSharedWorkbookBytes(source)),
                $"The source changed after a redirected save. Success={response.Success}. {response.ErrorMessage}");
            Assert.False(response.Success);
            Assert.Contains("path changed", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
            using var state = JsonDocument.Parse(Assert.IsType<string>(response.PartialState));
            var save = state.RootElement.GetProperty("save");
            Assert.True(save.GetProperty("pathChanged").GetBoolean());
            Assert.Equal(dirtyAfterRedirect, save.GetProperty("hasUnsavedChanges").GetBoolean());
            Assert.False(state.RootElement.TryGetProperty("targetSaveConfirmed", out _));
            Assert.Equal("unknown", state.RootElement.GetProperty("outcome").GetString());
            Assert.Same(batch, service.SessionManager.GetSession(retained));
            await CloseSessionAsync(service, retained, save: false);
            var reopened = await OpenSessionAsync(service, source);
            sessions[reopened] = 0;
            Assert.Equal("Moved marker", await ReadMarkerAsync(service, reopened, "Transferred"));
            await CloseSessionAsync(service, reopened, save: false);
        });
    }

    private static async Task AssertTransferSourceAsync(ExcelMcpService service, string session, string? movedSheet)
    {
        var list = await service.ProcessAsync(new ServiceRequest { Command = "sheet.list", SessionId = session });
        RequireSuccess(list);
        using var sheets = JsonDocument.Parse(list.Result!);
        var items = sheets.RootElement.GetProperty("worksheets");
        Assert.Equal(movedSheet is null ? 2 : 1, items.GetArrayLength());
        if (movedSheet is not null)
            Assert.DoesNotContain(items.EnumerateArray(), sheet => sheet.GetProperty("name").GetString() == movedSheet);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task TemporaryBatch_RecoveryPreservesTargetConfirmationAndSourceEvidence(bool simulatedBusy)
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var (source, target, sourceBytes, retained) = await PrepareRetainedMoveAsync(service, directory, sessions);
            var targetBytes = ReadSharedWorkbookBytes(target);
            var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(retained));
            var previous = ExcelShutdownService.BeforeSaveHookForTests;
            int attempts = 0, vetoes = 0;
            ServiceResponse response;
            try
            {
                if (!simulatedBusy)
                    batch.Execute((context, _) => CancelSaveAndMarkCleanOnce(context.App, source, () => vetoes++));
                ExcelShutdownService.BeforeSaveHookForTests = () =>
                {
                    if (++attempts == 2 && simulatedBusy)
                    {
                        // Model an indeterminate source reply at the exception boundary.
                        var busy = Marshal.GetExceptionForHR(unchecked((int)0x800AC472));
                        throw new WorkbookSaveIncompleteException("source.xlsx", null, null, null, busy);
                    }
                };
                response = await service.ProcessAsync(new ServiceRequest { Command = "session.save", SessionId = retained });
            }
            finally
            {
                ExcelShutdownService.BeforeSaveHookForTests = previous;
            }

            Assert.False(response.Success);
            Assert.Equal(2, attempts);
            Assert.Equal(simulatedBusy ? 0 : 1, vetoes);
            Assert.Same(batch, service.SessionManager.GetSession(retained));
            Assert.NotEqual(targetBytes, ReadSharedWorkbookBytes(target));
            Assert.Equal(sourceBytes, ReadSharedWorkbookBytes(source));
            if (simulatedBusy)
            {
                Assert.Equal("Busy", response.ErrorCategory);
                Assert.Equal("0x800AC472", response.HResult);
            }
            using var state = JsonDocument.Parse(Assert.IsType<string>(response.PartialState));
            Assert.Equal("unknown", state.RootElement.GetProperty("outcome").GetString());
            var dirty = state.RootElement.GetProperty("save").GetProperty("hasUnsavedChanges");
            Assert.Equal(simulatedBusy ? JsonValueKind.Null : JsonValueKind.False, dirty.ValueKind);
            Assert.Contains("confirmed the target save", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
            Assert.True(state.RootElement.GetProperty("targetSaveConfirmed").GetBoolean());
            await CloseSessionAsync(service, retained, save: false);
        });
    }

    [Theory]
    [InlineData(false, false, false, false, false)]
    [InlineData(true, false, false, false, false)]
    [InlineData(false, true, false, false, false)]
    [InlineData(true, true, false, false, false)]
    [InlineData(false, true, true, false, false)]
    [InlineData(false, true, false, true, false)]
    [InlineData(false, true, false, true, true)]
    [InlineData(true, true, false, true, false)]
    public async Task TemporaryBatch_CompletedCrossFileCall_ClosesOnlyOnSuccess(
        bool move, bool failSave, bool readOnlySource, bool renameTarget, bool usePathAliases)
    {
        var directory = Path.GetFullPath(Path.Join(AppContext.BaseDirectory,
            "..", "..", "..", "..", "..", "artifacts", $"tb-{Guid.NewGuid():N}"));
        Directory.CreateDirectory(directory);
        using var processes = new TestExcelProcessScope();
        var service = new ExcelMcpService();
        var source = Path.Join(directory, "source.xlsx");
        var failure = await Record.ExceptionAsync(async () =>
        {
            var target = Path.Join(directory, "target.xlsx");
            var session = await CreateSessionAsync(service, source);
            await WriteMarkerAsync(service, session, "Completed transfer");
            await CreateSheetAsync(service, session, "Keep");
            await CloseSessionAsync(service, session, save: true);
            session = await CreateSessionAsync(service, target);
            RequireSuccess(await service.ProcessAsync(new ServiceRequest
            {
                Command = "sheet.rename",
                SessionId = session,
                Args = JsonSerializer.Serialize(new { oldName = "Sheet1", newName = "Destination" })
            }));
            await CloseSessionAsync(service, session, save: true);
            if (readOnlySource)
            {
                ExcelSession.TemporaryBatchCreatedForTests = batch =>
                {
                    batch.WaitForStartup();
                    batch.Execute((_, _) => batch.GetWorkbook(source).ChangeFileAccess(Excel.XlFileAccess.xlReadOnly));
                };
            }
            if (failSave)
                ExcelShutdownService.BeforeSaveHookForTests = () =>
                    throw new InvalidOperationException("Original temporary save failure.");
            var response = await service.ProcessAsync(new ServiceRequest
            {
                Command = move ? "sheet.move-to-file" : "sheet.copy-to-file",
                Args = JsonSerializer.Serialize(new
                {
                    sourceFile = usePathAliases ? Path.Join(directory, ".", "source.xlsx") : source,
                    targetFile = usePathAliases ? Path.Join(directory, ".", "target.xlsx") : target,
                    sourceSheet = "Sheet1"
                })
            });
            ExcelShutdownService.BeforeSaveHookForTests = null;
            if (failSave)
            {
                Assert.False(response.Success);
                Assert.Equal("InvalidOperationException", response.ExceptionType);
                Assert.Contains("Original temporary save failure.", response.ErrorMessage, StringComparison.Ordinal);
                var retained = Assert.Single(service.SessionManager.ActiveSessionIds);
                Assert.Equal(retained, response.SessionId);
                using var partial = JsonDocument.Parse(response.PartialState!);
                Assert.True(partial.RootElement.GetProperty("retained").GetBoolean());
                Assert.False(partial.RootElement.GetProperty("operation").GetProperty("executionPending").GetBoolean());
                Assert.False(partial.RootElement.GetProperty("operation").GetProperty("waitExpired").GetBoolean());
                if (renameTarget)
                {
                    var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(retained));
                    var renamed = Path.Join(directory, "target-renamed.xlsx");
                    batch.Execute((_, _) => batch.GetWorkbook(target).SaveAs(renamed));
                    if (move)
                    {
                        // This native Save As is not reflected in the two session paths yet.
                        var originalSource = ReadSharedWorkbookBytes(source);
                        var originalTarget = ReadSharedWorkbookBytes(target);
                        var redirected = ReadSharedWorkbookBytes(renamed);
                        var stale = await service.ProcessAsync(new ServiceRequest { Command = "session.save", SessionId = retained });
                        Assert.True(originalSource.AsSpan().SequenceEqual(ReadSharedWorkbookBytes(source)),
                            $"Stored source deletion before reconciling the target. Success={stale.Success}. {stale.ErrorMessage}");
                        Assert.False(stale.Success);
                        Assert.Contains("discover", stale.ErrorMessage, StringComparison.OrdinalIgnoreCase);
                        Assert.Equal(originalTarget, ReadSharedWorkbookBytes(target));
                        Assert.Equal(redirected, ReadSharedWorkbookBytes(renamed));
                        Assert.Equal(new[] { source, target }, service.SessionManager.GetOwnedFilePaths(retained));
                    }
                    var discovery = await service.SessionManager.DiscoverOpenWorkbooksAsync(batch.ProcessIdentity);
                    Assert.True(discovery.Complete, string.Join("; ", discovery.Errors.Select(error => error.Message)));
                    Assert.Contains(discovery.Workbooks, workbook => workbook.Location == renamed);
                    Assert.True(service.SessionManager.TryGetFilePath(retained, out var selected));
                    Assert.Equal(source, selected);
                    Assert.Equal(source, batch.WorkbookPath);
                    batch.Execute((context, _) =>
                    {
                        Assert.Equal(source, context.Book.FullName);
                        Assert.Equal(renamed, batch.GetWorkbook(renamed).FullName);
                    });
                    Assert.Equal(new[] { source, renamed }, service.SessionManager.GetOwnedFilePaths(retained));
                    var listed = await service.ProcessAsync(new ServiceRequest
                    {
                        Command = "session.list"
                    });
                    RequireSuccess(listed);
                    using var sessions = JsonDocument.Parse(listed.Result!);
                    Assert.Equal(new[] { source, renamed }, Assert.Single(
                        sessions.RootElement.GetProperty("sessions").EnumerateArray())
                        .GetProperty("filePaths").EnumerateArray().Select(path => path.GetString()));
                    var sheetResponse = await service.ProcessAsync(new ServiceRequest
                    {
                        Command = "sheet.list",
                        SessionId = retained,
                        Args = JsonSerializer.Serialize(new { filePath = renamed })
                    });
                    RequireSuccess(sheetResponse);
                    using var worksheets = JsonDocument.Parse(sheetResponse.Result!);
                    Assert.Equal(2, worksheets.RootElement.GetProperty("worksheets").GetArrayLength());
                    Assert.Throws<KeyNotFoundException>(() => batch.Execute((_, _) => batch.GetWorkbook(target)));
                    target = renamed;
                }
                if (readOnlySource)
                {
                    var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(retained));
                    batch.Execute((_, _) =>
                    {
                        Assert.True(batch.GetWorkbook(source).ReadOnly);
                        Assert.True(batch.GetWorkbook(source).Saved);
                        Assert.False(batch.GetWorkbook(target).Saved);
                    });
                }
                RequireSuccess(await service.ProcessAsync(new ServiceRequest { Command = "session.save", SessionId = retained }));
                await CloseSessionAsync(service, retained, save: false);
            }
            else
                RequireSuccess(response);
            Assert.Empty(service.SessionManager.ActiveSessionIds);
            var reopened = await OpenSessionAsync(service, target);
            Assert.Equal("Completed transfer", await ReadMarkerAsync(service, reopened));
            await CloseSessionAsync(service, reopened, save: false);
            reopened = await OpenSessionAsync(service, source);
            await AssertTransferSourceAsync(service, reopened, move ? "Sheet1" : null);
            await CloseSessionAsync(service, reopened, save: false);
        });
        ExcelShutdownService.BeforeSaveHookForTests = null;
        ExcelSession.TemporaryBatchCreatedForTests = null;
        var cleanup = Record.Exception(() =>
        {
            foreach (var session in service.SessionManager.ActiveSessionIds)
                service.SessionManager.CloseSession(session, save: false);
            service.Dispose();
            if (processes.FindLeftovers() is { } leftover)
                throw leftover;
            Directory.Delete(directory, recursive: true);
        });
        if (failure is not null && cleanup is not null)
            throw new AggregateException(failure, cleanup);
        if (failure is not null || cleanup is not null)
            ExceptionDispatchInfo.Capture((failure ?? cleanup)!).Throw();
    }

    [Theory]
    [InlineData(false, false, false, false)]
    [InlineData(true, false, false, false)]
    [InlineData(false, true, false, false)]
    [InlineData(true, true, false, false)]
    [InlineData(false, false, true, false)]
    [InlineData(true, false, true, false)]
    [InlineData(false, false, false, true)]
    public async Task TemporaryBatch_CrossFileWaitExpires_RetainsWorkerAndExactWorkbooks(
        bool move, bool startup, bool failSave, bool loseController)
    {
        var directory = Path.GetFullPath(Path.Join(AppContext.BaseDirectory,
            "..", "..", "..", "..", "..", "artifacts", $"tb-{Guid.NewGuid():N}"));
        Directory.CreateDirectory(directory);
        using var processes = new TestExcelProcessScope();
        var service = new ExcelMcpService();
        using var controller = loseController ? Process.Start(new ProcessStartInfo("pwsh")
        {
            ArgumentList = { "-NoProfile", "-Command", "[Console]::ReadLine() | Out-Null" },
            RedirectStandardInput = true,
            UseShellExecute = false,
            CreateNoWindow = true
        })! : null;
        var registration = new WorkerRegistration($"excelmcp-worker-{Guid.NewGuid():N}",
            WorkerProcess.Current, controller is null ? WorkerProcess.Current : WorkerProcess.From(controller),
            Guid.NewGuid().ToString("N"),
            WorkerRegistry.Build, null);
        using var host = new ExcelWorkerHost(registration, service);
        var running = Task.CompletedTask;
        var worker = new ExcelWorkerClient(registration, WorkerProcess.Current, registration.Generation);
        using var release = new ManualResetEventSlim();
        var saving = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        ExcelBatch? temporary = null;
        Task<ServiceResponse>? operation = null;
        var failure = await Record.ExceptionAsync(async () =>
        {
            var source = Path.Join(directory, "source.xlsx");
            var target = Path.Join(directory, "target.xlsx");
            var session = await CreateSessionAsync(service, source);
            await WriteMarkerAsync(service, session, "Source marker");
            await CreateSheetAsync(service, session, "Keep");
            RequireSuccess(await service.ProcessAsync(new ServiceRequest
            {
                Command = "sheet.rename",
                SessionId = session,
                Args = JsonSerializer.Serialize(new { oldName = "Sheet1", newName = "Transferred" })
            }));
            await CloseSessionAsync(service, session, save: true);
            session = await CreateSessionAsync(service, target);
            await WriteMarkerAsync(service, session, "Target marker");
            await CloseSessionAsync(service, session, save: true);
            var sourceBytes = await File.ReadAllBytesAsync(source);
            var targetBytes = await File.ReadAllBytesAsync(target);
            running = host.RunAsync();
            if (!loseController)
                await worker.InitializeAsync();
            ExcelSession.TemporaryBatchTimeoutForTests = TimeSpan.FromSeconds(2);
            ExcelSession.TemporaryBatchStartupTimeoutForTests = startup ? TimeSpan.FromSeconds(2) : null;
            ExcelSession.TemporaryBatchCreatedForTests = batch => temporary = batch;
            void Block()
            {
                saving.TrySetResult();
                Assert.True(release.Wait(TimeSpan.FromSeconds(30)));
            }
            if (startup)
            {
                ExcelBatch.BeforeWorkbookOpenHook = (path, _) =>
                {
                    if (path == target)
                        Block();
                };
            }
            else
                ExcelShutdownService.BeforeSaveHookForTests = () =>
                {
                    Block();
                    if (failSave)
                        throw new InvalidOperationException("Cross-file save failed after worksheet transfer.");
                };
            var command = move ? "sheet.move-to-file" : "sheet.copy-to-file";
            var request = new ServiceRequest
            {
                Command = command,
                Args = JsonSerializer.Serialize(new
                {
                    sourceFile = source,
                    targetFile = target,
                    sourceSheet = "Transferred"
                })
            };
            operation = loseController
                ? Task.Run(() => service.ProcessAsync(request))
                : worker.ExecuteAsync(request, CancellationToken.None);
            await Task.WhenAny(saving.Task, operation).WaitAsync(TimeSpan.FromSeconds(15));
            if (operation.IsCompleted && !startup)
                Assert.Fail($"Cross-file callback did not reach save: {(await operation).ErrorMessage}");
            await saving.Task.WaitAsync(TimeSpan.FromSeconds(10));
            var response = await operation.WaitAsync(TimeSpan.FromSeconds(10));
            Assert.False(response.Success);
            if (controller is not null)
            {
                controller.StandardInput.Close();
                await controller.WaitForExitAsync().WaitAsync(TimeSpan.FromSeconds(10));
                await Task.Delay(TimeSpan.FromSeconds(5));
                Assert.False(running.IsCompleted, "Controller loss must not classify the retained temporary batch as empty.");
                Assert.Single(service.SessionManager.ActiveSessionIds);
                await worker.InitializeAsync();
            }
            var released = await worker.ReleaseAsync(CancellationToken.None);
            Assert.False(released.Success, "Worker release must refuse while a temporary native callback is pending.");
            Assert.Equal("Busy", released.ErrorCategory);
            Assert.Equal("Timeout", response.ErrorCategory);
            Assert.Equal(startup ? "ExcelStartupPendingException" : "TimeoutException", response.ExceptionType);
            Assert.Contains("timed out", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("Cannot dispose", response.ErrorMessage, StringComparison.Ordinal);
            Assert.Equal(command, response.Command);
            var retained = Assert.Single(service.SessionManager.ActiveSessionIds);
            Assert.Equal(retained, response.SessionId);
            var snapshot = await worker.ReadSnapshotAsync();
            Assert.Equal(new[] { source, target }, snapshot.OwnershipKeys[retained]);
            using (var partial = JsonDocument.Parse(response.PartialState!))
            {
                Assert.True(partial.RootElement.GetProperty("retained").GetBoolean());
                Assert.Equal(retained, partial.RootElement.GetProperty("sessionId").GetString());
                Assert.Equal(new[] { source, target },
                    partial.RootElement.GetProperty("filePaths").EnumerateArray().Select(path => path.GetString()));
                Assert.True(partial.RootElement.GetProperty("operation").GetProperty("executionPending").GetBoolean());
                if (!startup)
                    Assert.Equal(command, partial.RootElement.GetProperty("operation").GetProperty("command").GetString());
            }
            Assert.Equal(sourceBytes, ReadSharedWorkbookBytes(source));
            Assert.Equal(targetBytes, ReadSharedWorkbookBytes(target));
            var status = await service.ProcessAsync(new ServiceRequest { Command = "session.list" });
            RequireSuccess(status);
            using (var listed = JsonDocument.Parse(status.Result!))
            {
                var entry = Assert.Single(listed.RootElement.GetProperty("sessions").EnumerateArray());
                Assert.Equal(new[] { source, target },
                    entry.GetProperty("filePaths").EnumerateArray().Select(path => path.GetString()));
            }
            Assert.Same(temporary, service.SessionManager.GetSession(retained));
            Assert.True(service.SessionManager.GetOperationStatus(retained)!.ExecutionPending);
            Assert.True(service.SessionManager.GetOperationStatus(retained)!.WaitExpired);
            Assert.NotNull(temporary);
            using (var excel = Process.GetProcessById(temporary.ExcelProcessId!.Value))
            {
                var identity = Assert.IsType<ExcelProcessIdentity>(temporary.ProcessIdentity);
                Assert.Equal(identity.StartedAtUtcFileTime, excel.StartTime.ToUniversalTime().ToFileTimeUtc());
                // Reveal posts ShowWindowAsync. The window may still be hidden when the wait expires.
                Assert.True(SpinWait.SpinUntil(
                    () => ExcelWindowAssertions.IsVisible(identity),
                    TimeSpan.FromSeconds(3)), $"Excel window did not appear for {identity}.");
            }
            var record = Assert.Single(new WorkerRegistry().Read(), record => record.PipeName == registration.PipeName);
            Assert.Equal(temporary.ProcessIdentity, record.Excel);
            Assert.False(running.IsCompleted);
            Assert.False((await service.ProcessAsync(new ServiceRequest
            {
                Command = "session.close",
                SessionId = retained
            })).Success);
            Assert.Same(temporary, service.SessionManager.GetSession(retained));
            ExcelShutdownService.BeforeSaveHookForTests = null;
            ExcelBatch.BeforeWorkbookOpenHook = null;
            release.Set();
            await WaitForFixtureExcelReadyAsync(temporary);
            if (failSave)
            {
                var failedOperation = service.SessionManager.GetOperationStatus(retained)!;
                Assert.Equal("failed", failedOperation.State);
                Assert.False(failedOperation.ExecutionPending);
                Assert.Contains("Cross-file save failed after worksheet transfer.", failedOperation.ErrorMessage,
                    StringComparison.Ordinal);
            }
            var state = temporary.Execute((_, _) =>
            {
                var sourceBook = temporary.GetWorkbook(source);
                var targetBook = temporary.GetWorkbook(target);
                Excel.Worksheet? transferred = null;
                Excel.Sheets? targetSheets = null;
                Excel.Sheets? sourceSheets = null;
                Excel.Range? cell = null;
                try
                {
                    targetSheets = targetBook.Worksheets;
                    sourceSheets = sourceBook.Worksheets;
                    transferred = (Excel.Worksheet)targetSheets[startup ? "Sheet1" : "Transferred"];
                    cell = transferred.Range["A1"];
                    return (SourceSheets: sourceSheets.Count, TargetSheets: targetSheets.Count,
                        Marker: (string)cell.Value2, SourceSaved: sourceBook.Saved, TargetSaved: targetBook.Saved);
                }
                finally
                {
                    ComUtilities.Release(ref cell);
                    ComUtilities.Release(ref transferred);
                    ComUtilities.Release(ref sourceSheets);
                    ComUtilities.Release(ref targetSheets);
                }
            });
            Assert.Equal(move && !startup ? 1 : 2, state.SourceSheets);
            Assert.Equal(startup ? 1 : 2, state.TargetSheets);
            Assert.Equal(startup ? "Target marker" : "Source marker", state.Marker);
            Assert.Equal(!move || !failSave, state.SourceSaved);
            Assert.Equal(!failSave, state.TargetSaved);
            if (failSave)
            {
                Assert.Equal(sourceBytes, ReadSharedWorkbookBytes(source));
                Assert.Equal(targetBytes, ReadSharedWorkbookBytes(target));
                if (!move)
                {
                    var discovery = await service.SessionManager.DiscoverOpenWorkbooksAsync(temporary.ProcessIdentity);
                    Assert.True(discovery.Complete, string.Join("; ", discovery.Errors.Select(error => error.Message)));
                    var secondary = Assert.Single(discovery.Workbooks, workbook => workbook.Location == target);
                    Assert.True(service.SessionManager.TryGetFilePath(retained, out var primary));
                    Assert.Equal(source, primary);
                    var attach = Assert.Throws<InvalidOperationException>(() =>
                        service.SessionManager.AttachWorkbook(secondary.WorkbookId));
                    Assert.Contains("already managed", attach.Message, StringComparison.OrdinalIgnoreCase);
                    Assert.Equal(new[] { source, target }, service.SessionManager.GetOwnedFilePaths(retained));
                }
                RequireSuccess(await service.ProcessAsync(new ServiceRequest
                {
                    Command = "session.save",
                    SessionId = retained
                }));
                var saved = temporary.Execute((_, _) =>
                    (Source: temporary.GetWorkbook(source).Saved, Target: temporary.GetWorkbook(target).Saved));
                Assert.True(saved.Source);
                Assert.True(saved.Target);
            }
            Assert.Same(temporary, service.SessionManager.GetSession(retained));
            await CloseSessionAsync(service, retained, save: false);
            Assert.Empty(service.SessionManager.ActiveSessionIds);
            RequireSuccess(await worker.ReleaseAsync(CancellationToken.None));
            await running.WaitAsync(TimeSpan.FromSeconds(15));
            using var verification = new ExcelMcpService();
            var reopened = await OpenSessionAsync(verification, target);
            Assert.Equal(startup ? "Target marker" : "Source marker",
                await ReadMarkerAsync(verification, reopened, startup ? "Sheet1" : "Transferred"));
            await CloseSessionAsync(verification, reopened, save: false);
        });
        ExcelSession.TemporaryBatchCreatedForTests = null;
        ExcelSession.TemporaryBatchTimeoutForTests = null;
        ExcelSession.TemporaryBatchStartupTimeoutForTests = null;
        ExcelShutdownService.BeforeSaveHookForTests = null;
        ExcelBatch.BeforeWorkbookOpenHook = null;
        release.Set();
        var cleanup = await Record.ExceptionAsync(async () =>
        {
            if (controller is { HasExited: false })
            {
                controller.StandardInput.Close();
                await controller.WaitForExitAsync().WaitAsync(TimeSpan.FromSeconds(10));
            }
            if (operation is not null)
                await operation.WaitAsync(TimeSpan.FromSeconds(15));
            if (temporary is not null && temporary.IsExcelProcessAlive())
            {
                await WaitForFixtureExcelReadyAsync(temporary);
                if (!service.SessionManager.ActiveSessionIds.Any(id =>
                    ReferenceEquals(service.SessionManager.GetSession(id), temporary)))
                    temporary.Close();
            }
            foreach (var session in service.SessionManager.ActiveSessionIds)
                service.SessionManager.CloseSession(session, save: false);
            if (!running.IsCompleted)
                RequireSuccess(await worker.ReleaseAsync(CancellationToken.None));
            await running.WaitAsync(TimeSpan.FromSeconds(15));
            service.Dispose();
            if (processes.FindLeftovers() is { } leftover)
                throw leftover;
            Directory.Delete(directory, recursive: true);
        });
        if (failure is not null && cleanup is not null)
            throw new AggregateException(failure, cleanup);
        if (failure is not null || cleanup is not null)
            ExceptionDispatchInfo.Capture((failure ?? cleanup)!).Throw();
    }

    private static async Task WaitForFixtureExcelReadyAsync(ExcelBatch batch)
    {
        var timer = Stopwatch.StartNew();
        while (batch.GetRefreshState() != WorkbookRefreshState.Ready)
        {
            Assert.True(timer.Elapsed < TimeSpan.FromSeconds(15), "Fixture Excel batch did not become ready.");
            await Task.Delay(50);
        }
    }

    internal static byte[] ReadSharedWorkbookBytes(string path)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        var bytes = new byte[stream.Length];
        stream.ReadExactly(bytes);
        return bytes;
    }
}
