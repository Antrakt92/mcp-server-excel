using System.Text.Json;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Service.Tests;

public sealed partial class ServiceWorkbookLifecycleTests
{
    [Fact]
    public async Task Shutdown_LeavesSavedWorkbookAtUnconfirmedNewLocationOpen()
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var id = await CreateSessionAsync(service, Path.Join(directory, "book.xlsx"));
            sessions[id] = 0;
            var moved = Path.Join(Directory.CreateDirectory(Path.Join(directory, "Moved")).FullName, "book.xlsx");
            await WriteMarkerAsync(service, id, "saved in new location");
            var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(id));
            batch.Execute((ctx, _) => ctx.Book.SaveAs(moved, ComInteropConstants.XlOpenXmlWorkbook));
            Assert.True(batch.Execute((ctx, _) => ctx.Book.Saved));
            var hash = await HashPhysicalWorkbookAsync(moved);

            var report = service.RequestShutdown();

            Assert.Contains("changed location", report, StringComparison.OrdinalIgnoreCase);
            Assert.Same(batch, service.SessionManager.GetSession(id));
            Assert.True(batch.Execute((ctx, _) => ctx.App.Visible));
            Assert.Equal(moved, batch.Execute((ctx, _) => ctx.Book.FullName), ignoreCase: true);
            Assert.Equal(hash, await HashPhysicalWorkbookAsync(moved));
        });
    }

    [Fact]
    public async Task Shutdown_EditDuringSavedWorkbookClose_StopsAndLeavesChanges()
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var id = await CreateSessionAsync(service, Path.Join(directory, "edit-during-shutdown.xlsx"));
            sessions[id] = 0;
            await CreateSheetAsync(service, id, "DeleteAfterRefusal");
            RequireSuccess(await service.ProcessAsync(new ServiceRequest
            {
                Command = "range.set-values",
                SessionId = id,
                Args = """{"sheetName":"DeleteAfterRefusal","rangeAddress":"A1","values":[["nonempty sheet"]],"overwritePolicy":"allow"}"""
            }));
            RequireSuccess(await service.ProcessAsync(new ServiceRequest { Command = "session.save", SessionId = id }));
            var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(id));
            var alertsEnabled = false;
            Excel.AppEvents_WorkbookBeforeCloseEventHandler? beforeClose = null;
            batch.Execute((context, _) =>
            {
                Assert.True(context.Book.Saved);
                Assert.False(context.App.DisplayAlerts);
                beforeClose = (Excel.Workbook workbook, ref bool cancel) =>
                {
                    cancel = true;
                    context.App.WorkbookBeforeClose -= beforeClose;
                    alertsEnabled = context.App.DisplayAlerts;
                    Excel.Sheets? sheets = null;
                    Excel.Worksheet? sheet = null;
                    Excel.Range? cell = null;
                    try
                    {
                        sheets = workbook.Worksheets;
                        sheet = (Excel.Worksheet)sheets["Sheet1"];
                        cell = sheet.Range["A1"];
                        cell.Value2 = "edit made during close";
                    }
                    finally
                    {
                        ComUtilities.Release(ref cell);
                        ComUtilities.Release(ref sheet);
                        ComUtilities.Release(ref sheets);
                    }
                };
                context.App.WorkbookBeforeClose += beforeClose;
            });

            var shutdown = await service.ProcessAsync(new ServiceRequest { Command = "service.shutdown" });
            Assert.True(shutdown.Success, shutdown.ErrorMessage);
            Assert.Contains("did not close", shutdown.PartialState, StringComparison.OrdinalIgnoreCase);
            Assert.True(alertsEnabled);
            Assert.Same(batch, service.SessionManager.GetSession(id));
            Assert.Equal("SessionUnavailable", (await service.ProcessAsync(new ServiceRequest
            {
                Command = "range.get-values",
                SessionId = id,
                Args = """{"sheetName":"Sheet1","rangeAddress":"A1"}"""
            })).ErrorCategory);
            batch.Execute((context, _) =>
            {
                Excel.Sheets? sheets = null;
                Excel.Worksheet? sheet = null;
                Excel.Range? cell = null;
                try
                {
                    Assert.False(context.Book.Saved);
                    sheets = context.Book.Worksheets;
                    Assert.Equal(2, sheets.Count);
                    sheet = (Excel.Worksheet)sheets["Sheet1"];
                    cell = sheet.Range["A1"];
                    Assert.Equal("edit made during close", ((object)cell.Value2));
                }
                finally
                {
                    ComUtilities.Release(ref cell);
                    ComUtilities.Release(ref sheet);
                    ComUtilities.Release(ref sheets);
                }
            });
        });
    }

    [Fact]
    public async Task Shutdown_CallbackCompletesAfterWaitExpires_StopsAndReportsThenHandsOver()
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var path = Path.Join(directory, "late-shutdown.xlsx");
            var id = GetSessionId(await service.ProcessAsync(new ServiceRequest
            {
                Command = "session.create",
                Args = JsonSerializer.Serialize(new { filePath = path, timeoutSeconds = 10 })
            }));
            sessions[id] = 0;
            await WriteMarkerAsync(service, id, "unsaved after expired shutdown wait");
            var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(id));
            var identity = Assert.IsType<ExcelProcessIdentity>(batch.ProcessIdentity);
            using var release = new ManualResetEventSlim();
            var entered = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            batch.BeforeRefreshStateReadHookForTests = () =>
            {
                entered.TrySetResult();
                Assert.True(release.Wait(TimeSpan.FromSeconds(60)));
            };
            var shutdown = Task.Run(() => service.ProcessAsync(new ServiceRequest { Command = "service.shutdown" }));
            try
            {
                await entered.Task.WaitAsync(TimeSpan.FromSeconds(15));
                var expired = await shutdown.WaitAsync(TimeSpan.FromSeconds(20));
                Assert.True(expired.Success, expired.ErrorMessage);
                Assert.Contains("wait expired", expired.PartialState, StringComparison.OrdinalIgnoreCase);
                Assert.Contains($"Excel process {identity.ProcessId}", expired.PartialState, StringComparison.Ordinal);
                Assert.False(((IExcelBatchCloseState)batch).ShutdownCommitted);
                Assert.Same(batch, service.SessionManager.GetSession(id));
                Assert.False(SessionManager.IsExcelProcessPreserved(identity));

                batch.BeforeRefreshStateReadHookForTests = null;
                release.Set();
                Assert.True(SpinWait.SpinUntil(
                    () => ((IExcelBatchCloseState)batch).ShutdownCommitted
                        && !batch.OperationStatus.ExecutionPending,
                    TimeSpan.FromSeconds(15)));
                service.SessionManager.Dispose();
                sessions.TryRemove(id, out _);
                Assert.Equal(0, service.SessionManager.ActiveSessionCount);
                Assert.False(service.SessionManager.HasActiveConnections);
                Assert.True(SessionManager.IsExcelProcessPreserved(identity));
                Assert.True(OwnedProcessGuard.MatchesLiveProcess(identity));
            }
            finally
            {
                batch.BeforeRefreshStateReadHookForTests = null;
                release.Set();
                await shutdown.WaitAsync(TimeSpan.FromSeconds(20));
                batch.Dispose();
                using var cleanup = new ExcelMcpService();
                var attachedId = await AttachHandoverAsync(cleanup, path);
                Assert.Equal("unsaved after expired shutdown wait", await ReadMarkerAsync(cleanup, attachedId));
                await CloseSessionAsync(cleanup, attachedId, save: false);
            }
        });
    }

    [Theory]
    [InlineData(null)]
    [InlineData("session.save")]
    [InlineData("workbook.save-as")]
    [InlineData("session.close")]
    public async Task Shutdown_HandsOverUnsavedWorkbookWithoutSavingAndClosesSavedWorkbook(string? vetoedCommand)
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var path = Path.Join(directory, "handover.xlsx");
            var id = await CreateSessionAsync(service, path);
            sessions[id] = 0;
            await WriteMarkerAsync(service, id, "saved baseline");
            RequireSuccess(await service.ProcessAsync(new ServiceRequest { Command = "session.save", SessionId = id }));
            var lateEdit = vetoedCommand == "session.close";
            if (!lateEdit)
                await WriteMarkerAsync(service, id, "unsaved handover");
            var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(id));
            if (vetoedCommand is not null)
            {
                var vetoes = 0;
                void InstallVeto() => batch.Execute((context, _) =>
                {
                    if (lateEdit)
                        WriteLateCloseSaveMarker(context.Book, "unsaved handover");
                    CancelSaveAndMarkCleanOnce(context.App, path, () => vetoes++);
                });
                if (lateEdit)
                    service.SessionManager.BeforeCloseSessionHookForTests = InstallVeto;
                else
                    InstallVeto();
                ServiceResponse response;
                try
                {
                    response = await service.ProcessAsync(new ServiceRequest
                    {
                        Command = vetoedCommand,
                        SessionId = id,
                        Args = vetoedCommand switch
                        {
                            "workbook.save-as" => JsonSerializer.Serialize(new { targetPath = path, overwrite = true }),
                            "session.close" => """{"save":true}""",
                            _ => null
                        }
                    });
                }
                finally
                {
                    service.SessionManager.BeforeCloseSessionHookForTests = null;
                }
                Assert.Equal(1, vetoes);
                Assert.False(response.Success);
                Assert.True(batch.Execute((context, _) => context.Book.Saved));
            }
            var savedId = await CreateSessionAsync(service, Path.Join(directory, "saved.xlsx"));
            sessions[savedId] = 0;
            var savedBatch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(savedId));
            var handedOver = false;
            try
            {
                RequireSuccess(await service.ProcessAsync(new ServiceRequest { Command = "service.shutdown" }));
                handedOver = true;
                sessions.TryRemove(id, out _);
                sessions.TryRemove(savedId, out _);
                service.Dispose();
                service.Dispose();
                Assert.True(batch.IsExcelProcessAlive());
                Assert.False(savedBatch.IsExcelProcessAlive());

                using var replacement = new ExcelMcpService();
                var attachedId = await AttachHandoverAsync(replacement, path);
                Assert.Equal("unsaved handover", await ReadMarkerAsync(replacement, attachedId));
                var attached = replacement.SessionManager.GetSession(attachedId)!;
                attached.Execute((context, _) =>
                {
                    Assert.Equal(vetoedCommand is not null, context.Book.Saved);
                    Assert.True(context.App.Visible);
                    Assert.True(context.App.DisplayAlerts);
                });
                await CloseSessionAsync(replacement, attachedId, save: false);
                var reopened = await OpenSessionAsync(replacement, path);
                Assert.Equal("saved baseline", await ReadMarkerAsync(replacement, reopened));
                await CloseSessionAsync(replacement, reopened, save: false);
            }
            finally
            {
                if (handedOver && batch.IsExcelProcessAlive())
                {
                    using var cleanup = new ExcelMcpService();
                    var cleanupId = await AttachHandoverAsync(cleanup, path);
                    await CloseSessionAsync(cleanup, cleanupId, save: false);
                }
            }
        });
    }

    [Fact]
    public async Task Shutdown_CopyTargetSaveVetoMarkedSaved_HandsOverOnlyTheDestination()
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var sourceFile = Path.Join(directory, "source.xlsx");
            var targetFile = Path.Join(directory, "target.xlsx");
            foreach (var (path, marker) in new[] { (sourceFile, "Copied marker"), (targetFile, "Original target") })
            {
                var id = await CreateSessionAsync(service, path);
                sessions[id] = 0;
                PrepareSaveMarkerWorkbook(Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(id)));
                await WriteMarkerAsync(service, id, marker);
                await CloseSessionAsync(service, id, save: true);
                sessions.TryRemove(id, out _);
            }
            var sourceBytes = File.ReadAllBytes(sourceFile);
            var targetBytes = File.ReadAllBytes(targetFile);
            var vetoes = 0;
            ServiceResponse copy;
            var previousHook = ExcelBatch.AfterWorkbookOpenHookForTests;
            try
            {
                ExcelBatch.AfterWorkbookOpenHookForTests = (application, opened) =>
                {
                    if (!string.Equals(((Excel.Workbook)opened).FullName, targetFile, StringComparison.OrdinalIgnoreCase))
                        return;
                    CancelSaveAndMarkCleanOnce((Excel.Application)application, targetFile, () => vetoes++);
                };
                copy = await service.ProcessAsync(new ServiceRequest
                {
                    Command = "sheet.copy-to-file",
                    Args = JsonSerializer.Serialize(new
                    {
                        sourceFile,
                        sourceSheet = "Sheet1",
                        targetFile,
                        targetSheetName = "Transferred"
                    })
                });
            }
            finally
            {
                ExcelBatch.AfterWorkbookOpenHookForTests = previousHook;
            }

            if (copy.SessionId is { } retained)
                sessions[retained] = 0;
            Assert.Equal(1, vetoes);
            Assert.False(copy.Success);
            Assert.Contains("save was not confirmed", copy.ErrorMessage, StringComparison.Ordinal);
            var session = Assert.Single(service.SessionManager.ActiveSessionIds);
            Assert.Equal(session, copy.SessionId);
            var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(session));
            var identity = Assert.IsType<ExcelProcessIdentity>(batch.ProcessIdentity);
            batch.Execute((_, _) =>
            {
                Assert.True(batch.GetWorkbook(sourceFile).Saved);
                Assert.True(batch.GetWorkbook(targetFile).Saved);
            });

            var shutdown = await service.ProcessAsync(new ServiceRequest { Command = "service.shutdown" });
            Assert.Empty(service.SessionManager.ActiveSessionIds);
            sessions.TryRemove(session, out _);
            await RunWithCleanupAsync(async (replacement, _, attachedSessions) =>
            {
                Exception? failure = null;
                try
                {
                    RequireSuccess(shutdown);
                    Assert.Null(shutdown.PartialState);
                    Assert.True(SessionManager.IsExcelProcessPreserved(identity));
                    Assert.True(OwnedProcessGuard.MatchesLiveProcess(identity));
                    var discovery = await DiscoverFixtureExcelAsync(identity, replacement.ProcessAsync);
                    RequireSuccess(discovery);
                    using var result = JsonDocument.Parse(discovery.Result!);
                    Assert.True(result.RootElement.GetProperty("complete").GetBoolean(), discovery.Result);
                    var survivor = Assert.Single(result.RootElement.GetProperty("workbooks").EnumerateArray());
                    Assert.Equal(targetFile, survivor.GetProperty("location").GetString(), ignoreCase: true);
                    var id = await AttachReviewWorkbookAsync(replacement, survivor);
                    var attached = Assert.IsType<AttachedWorkbookBatch>(replacement.SessionManager.GetSession(id));
                    Assert.Equal(identity, attached.Owner.ProcessIdentity);
                    attachedSessions[id] = 0;
                    Assert.True(attached.Execute((context, _) => context.App.Visible));
                    Assert.Equal("Original target", await ReadMarkerAsync(replacement, id));
                    Assert.Equal("Copied marker", await ReadMarkerAsync(replacement, id, "Transferred"));
                    Assert.Equal(sourceBytes, ReadSharedWorkbookBytes(sourceFile));
                    Assert.Equal(targetBytes, ReadSharedWorkbookBytes(targetFile));
                }
                catch (Exception ex) { failure = ex; }
                finally
                {
                    // Even a failed assertion before attach can leave one or both fixture books open.
                    try
                    {
                        await CloseDiscoveredWorkbooksAsync(replacement, attachedSessions,
                            () => DiscoverFixtureExcelAsync(identity, replacement.ProcessAsync),
                            identity.ProcessId, (sourceFile, null), (targetFile, null));
                    }
                    catch (Exception ex) { failure = PersistentServiceCleanupFailures.Combine(failure, ex); }
                }
                PersistentServiceCleanupFailures.ThrowIfFailed(failure);
            });
        });
    }

    private static void CancelSaveAndMarkCleanOnce(Excel.Application app, string path, Action onVeto)
    {
        Excel.AppEvents_WorkbookBeforeSaveEventHandler? veto = null;
        veto = (Excel.Workbook workbook, bool _, ref bool cancel) =>
        {
            if (!string.Equals(workbook.FullName, path, StringComparison.OrdinalIgnoreCase))
                return;
            cancel = true;
            workbook.Saved = true;
            onVeto();
            app.WorkbookBeforeSave -= veto;
        };
        app.WorkbookBeforeSave += veto;
    }

    private static async Task<string> AttachHandoverAsync(
        ExcelMcpService service, string path, int? processId = null)
    {
        var discovery = await service.ProcessAsync(new ServiceRequest { Command = "session.discover" });
        RequireSuccess(discovery);
        using var json = JsonDocument.Parse(discovery.Result!);
        var workbook = Assert.Single(json.RootElement.GetProperty("workbooks").EnumerateArray(),
            item => item.TryGetProperty("location", out var location)
                && string.Equals(location.GetString(), path, StringComparison.OrdinalIgnoreCase)
                && (!processId.HasValue
                    || !item.TryGetProperty("processId", out var discoveredProcessId)
                    || discoveredProcessId.GetInt32() == processId.Value));
        return GetSessionId(await service.ProcessAsync(new ServiceRequest
        {
            Command = "session.attach",
            Args = JsonSerializer.Serialize(new { workbookId = workbook.GetProperty("workbookId").GetString() })
        }));
    }
}
