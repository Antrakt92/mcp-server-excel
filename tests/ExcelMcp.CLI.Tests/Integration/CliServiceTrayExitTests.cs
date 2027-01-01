using System.Runtime.ExceptionServices;
using System.Text.Json;
using Sbroenne.ExcelMcp.CLI.Infrastructure;
using Sbroenne.ExcelMcp.CLI.Tests.Unit;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Service;
using Sbroenne.ExcelMcp.Tests.Shared;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.CLI.Tests.Integration;

[Collection("Sequential")]
[Trait("Layer", "CLI")]
[Trait("Category", "Integration")]
[Trait("Feature", "ServiceDaemon")]
[Trait("RequiresExcel", "true")]
[Trait("Speed", "Medium")]
public sealed class CliServiceTrayExitTests
{
    [Fact]
    public async Task Exit_AfterWorkbookWasClosedInExcel_DoesNotReportFailure()
    {
        await RunWithCleanupAsync(async (service, directory, _) =>
        {
            var sessionId = await OpenAsync(service, "session.create", Path.Join(directory, "already-closed.xlsx"));
            var batch = GetBatch(service, sessionId);
            batch.Execute((context, _) => context.Book.Close(SaveChanges: false));
            Assert.True(batch.IsExcelProcessAlive());
            var shutdowns = 0;
            var notifications = new List<(string Title, string Message, ToolTipIcon Icon)>();

            await CliServiceTrayTestHost.RunAsync(
                () => CreateTray(service, DialogResult.No, [], notifications, () => shutdowns++),
                tray => tray.ExitServiceAsync());

            Assert.Equal(1, shutdowns);
            Assert.Empty(notifications);
            Assert.Empty(service.SessionManager.ActiveSessionIds);
            Assert.False(batch.IsExcelProcessAlive());
        });
    }

    [Fact]
    public async Task Exit_AfterWorkbookWasClosedInExcel_ShowsExcelLeftOpenWithAnotherWorkbook()
    {
        await RunWithCleanupAsync(async (service, directory, cleanup) =>
        {
            var sessionId = await OpenAsync(service, "session.create", Path.Join(directory, "closed-by-user.xlsx"));
            var batch = GetBatch(service, sessionId);
            var neighborName = AddNeighbor(batch, "keep neighboring workbook");
            var observer = new SessionManager();
            cleanup.Add(observer.Dispose);
            cleanup.Add(() => CloseRetainedWorkbook(observer, batch, neighborName));
            var identity = Assert.IsType<ExcelProcessIdentity>(service.SessionManager.GetSessionProcessIdentity(sessionId));
            var hwnd = batch.Execute((context, _) =>
            {
                context.Book.Close(SaveChanges: false);
                return context.App.Hwnd;
            });
            var hiddenWindow = ExcelWindowAssertions.RequireHidden(identity, hwnd);
            var shutdowns = 0;
            var notifications = new List<(string Title, string Message, ToolTipIcon Icon)>();

            await CliServiceTrayTestHost.RunAsync(
                () => CreateTray(service, DialogResult.No, [], notifications, () => shutdowns++),
                tray => tray.ExitServiceAsync());

            Assert.Equal(1, shutdowns);
            Assert.DoesNotContain(notifications, notification => notification.Icon == ToolTipIcon.Error);
            Assert.True(batch.IsExcelProcessAlive());
            Assert.True(SpinWait.SpinUntil(
                () => ExcelWindowAssertions.IsVisible(identity, hiddenWindow),
                TimeSpan.FromSeconds(5)), "Excel left open with another workbook must be visible.");
            var retained = AttachRetainedWorkbook(observer, batch, neighborName);
            AssertWorkbook(retained.Batch, "keep neighboring workbook", saved: false, path: string.Empty);
        });
    }

    [Fact]
    public async Task Exit_WhileSessionCloseIsInProgress_AsksWithoutWaitingForIt()
    {
        await RunWithCleanupAsync(async (service, directory, cleanup) =>
        {
            var sessionId = await OpenAsync(service, "session.create", Path.Join(directory, "closing.xlsx"));
            var batch = GetBatch(service, sessionId);
            batch.Execute((context, _) => context.Book.Close(SaveChanges: false));
            var disposeLock = (Lock)batch.GetType()
                .GetField("_disposeLock", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!
                .GetValue(batch)!;
            var lockHeld = new ManualResetEventSlim();
            var releaseLock = new ManualResetEventSlim();
            cleanup.Add(lockHeld.Dispose);
            cleanup.Add(releaseLock.Dispose);
            var holder = new Thread(() =>
            {
                disposeLock.Enter();
                try
                {
                    lockHeld.Set();
                    releaseLock.Wait(TimeSpan.FromSeconds(30));
                }
                finally
                {
                    disposeLock.Exit();
                }
            })
            { IsBackground = true };
            cleanup.Add(() =>
            {
                releaseLock.Set();
                Assert.True(holder.Join(TimeSpan.FromSeconds(10)), "Dispose-lock owner did not exit.");
            });
            holder.Start();
            Assert.True(lockHeld.Wait(TimeSpan.FromSeconds(10)));
            var prompts = new List<string>();
            var shutdowns = 0;
            var notifications = new List<(string Title, string Message, ToolTipIcon Icon)>();
            var elapsed = System.Diagnostics.Stopwatch.StartNew();

            await CliServiceTrayTestHost.RunAsync(
                () => CreateTray(service, DialogResult.Cancel, prompts, notifications, () => shutdowns++),
                async tray =>
                {
                    await tray.ExitServiceAsync();
                    Assert.True(elapsed.Elapsed < TimeSpan.FromSeconds(3),
                        $"Exit waited {elapsed.Elapsed} for the close in progress.");
                });

            Assert.Equal(0, shutdowns);
            Assert.Empty(notifications);
            Assert.Contains("There are 1 sessions opened by ExcelMCP.", Assert.Single(prompts), StringComparison.Ordinal);
            Assert.Contains(sessionId, service.SessionManager.ActiveSessionIds);
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Exit_LeavesAttachedWorkbookOpenWithoutSaving(bool save)
    {
        await RunWithCleanupAsync(async (service, directory, cleanup) =>
        {
            var owner = new SessionManager();
            cleanup.Insert(cleanup.IndexOf(service.Dispose), owner.Dispose);
            var ownerId = owner.CreateSessionForNewFile(Path.Join(directory, "owner.xlsx"));
            var ownerBatch = Assert.IsAssignableFrom<IExcelBatch>(owner.GetSession(ownerId));
            var name = AddNeighbor(ownerBatch, "keep attached edits");
            cleanup.Insert(cleanup.IndexOf(service.Dispose), () => CloseNeighbor(ownerBatch, name));
            var discovery = await service.SessionManager.DiscoverOpenWorkbooksAsync(ProcessOf(ownerBatch));
            var selection = Assert.Single(discovery.Workbooks, book =>
                book.Name == name && book.ProcessId == ownerBatch.ExcelProcessId);
            var attached = service.SessionManager.AttachWorkbook(selection.WorkbookId);
            AssertWorkbook(GetBatch(service, attached.SessionId), "keep attached edits", saved: false, path: string.Empty);
            var ownedPath = Path.Join(directory, "tray-owned.xlsx");
            var ownedId = await OpenAsync(service, "session.create", ownedPath);
            await WriteMarkerAsync(service, ownedId, "owned saved marker");
            GetBatch(service, ownedId).Save();
            var ownedMarker = save ? "owned exit save marker" : "owned saved marker";
            if (save)
                await WriteMarkerAsync(service, ownedId, ownedMarker);
            AssertWorkbook(GetBatch(service, ownedId), ownedMarker, saved: !save, directory);
            var prompts = new List<string>();
            var shutdowns = 0;
            var notifications = new List<(string Title, string Message, ToolTipIcon Icon)>();
            var closes = new List<(string SessionId, bool Save, ServiceResponse Response)>();

            await CliServiceTrayTestHost.RunAsync(
                () => CreateTray(service, save ? DialogResult.Yes : DialogResult.No, prompts, notifications,
                    () => shutdowns++, closes),
                tray => tray.ExitServiceAsync());

            Assert.Equal(1, shutdowns);
            Assert.Empty(notifications);
            Assert.Contains("There are 1 sessions opened by ExcelMCP.", Assert.Single(prompts), StringComparison.Ordinal);
            if (save)
            {
                var close = Assert.Single(closes);
                Assert.Equal(ownedId, close.SessionId);
                Assert.True(close.Save);
                RequireSuccess(close.Response);
            }
            else
            {
                Assert.Empty(closes);
            }
            ownerBatch.Execute((context, _) =>
            {
                Excel.Workbooks? books = null;
                Excel.Workbook? book = null;
                try
                {
                    books = context.App.Workbooks;
                    Assert.Equal(2, books.Count);
                    book = books[name];
                    Assert.False(book.Saved);
                    Assert.Equal(string.Empty, book.Path);
                    Assert.Equal("keep attached edits", ReadMarker(book));
                }
                finally
                {
                    ComUtilities.Release(ref book);
                    ComUtilities.Release(ref books);
                }
            });
            var verifier = new ExcelMcpService();
            cleanup.Add(verifier.Dispose);
            var reopened = await OpenAsync(verifier, "session.open", ownedPath);
            AssertWorkbook(GetBatch(verifier, reopened), ownedMarker, saved: true, directory);
        });
    }

    [Fact]
    public async Task Exit_No_LeavesOwnedUnsavedEditsOpenAndSavedContentsUnchanged()
    {
        await RunWithCleanupAsync(async (service, directory, cleanup) =>
        {
            var path = Path.Join(directory, "unsaved.xlsx");
            var sessionId = await OpenAsync(service, "session.create", path);
            await WriteMarkerAsync(service, sessionId, "saved baseline");
            var batch = GetBatch(service, sessionId);
            batch.Save();
            await WriteMarkerAsync(service, sessionId, "unsaved owned marker");
            AssertWorkbook(batch, "unsaved owned marker", saved: false, directory);
            var observer = new SessionManager();
            cleanup.Add(observer.Dispose);
            cleanup.Add(() => CloseRetainedWorkbook(observer, batch, Path.GetFileName(path)));
            var prompts = new List<string>();
            var notifications = new List<(string Title, string Message, ToolTipIcon Icon)>();
            var shutdowns = 0;
            var closes = new List<(string SessionId, bool Save, ServiceResponse Response)>();

            await CliServiceTrayTestHost.RunAsync(
                () => CreateTray(service, DialogResult.No, prompts, notifications, () => shutdowns++, closes),
                tray => tray.ExitServiceAsync());

            Assert.Equal(1, shutdowns);
            Assert.Single(prompts);
            Assert.Empty(closes);
            Assert.DoesNotContain(notifications, notification => notification.Icon == ToolTipIcon.Error);
            var retained = AttachRetainedWorkbook(observer, batch, Path.GetFileName(path));
            AssertWorkbook(retained.Batch, "unsaved owned marker", saved: false, directory);
            Assert.True(retained.Batch.Execute((context, _) => context.App.Visible));
            observer.CloseSession(retained.SessionId, save: false);
            var verifier = new ExcelMcpService();
            cleanup.Add(verifier.Dispose);
            var reopened = await OpenAsync(verifier, "session.open", path);
            AssertWorkbook(GetBatch(verifier, reopened), "saved baseline", saved: true, directory);
        });
    }

    [Fact]
    public async Task Exit_Cancel_PreservesUnsavedWorkbookAndAcceptsFurtherWork()
    {
        await RunWithCleanupAsync(async (service, directory, _) =>
        {
            var sessionId = await OpenAsync(service, "session.create", Path.Join(directory, "cancel.xlsx"));
            await WriteMarkerAsync(service, sessionId, "saved baseline");
            var batch = GetBatch(service, sessionId);
            batch.Save();
            await WriteMarkerAsync(service, sessionId, "cancel keeps edits");
            var prompts = new List<string>();
            var notifications = new List<(string Title, string Message, ToolTipIcon Icon)>();
            var shutdowns = 0;
            var closes = new List<(string SessionId, bool Save, ServiceResponse Response)>();

            await CliServiceTrayTestHost.RunAsync(
                () => CreateTray(service, DialogResult.Cancel, prompts, notifications, () => shutdowns++, closes),
                async tray =>
                {
                    await tray.ExitServiceAsync();
                    await tray.ExitServiceAsync();
                });

            Assert.Equal(2, prompts.Count);
            Assert.Equal(0, shutdowns);
            Assert.Empty(closes);
            Assert.Empty(notifications);
            Assert.Same(batch, service.SessionManager.GetSession(sessionId));
            AssertWorkbook(batch, "cancel keeps edits", saved: false, directory);
            RequireSuccess(await service.ProcessAsync(new ServiceRequest { Command = "session.list" }));
            RequireSuccess(await CloseAsync(service, sessionId, save: false));
        });
    }

    [Fact]
    public async Task Exit_WhenExcelCancelsRequestedSave_ReportsFailureAndKeepsServiceAndEdits()
    {
        await RunWithCleanupAsync(async (service, directory, cleanup) =>
        {
            var path = Path.Join(directory, "cancelled-save.xlsx");
            var sessionId = await OpenAsync(service, "session.create", path);
            await WriteMarkerAsync(service, sessionId, "saved baseline");
            RequireSuccess(await CloseAsync(service, sessionId, save: true));
            sessionId = await OpenAsync(service, "session.open", path);
            var batch = GetBatch(service, sessionId);
            await WriteMarkerAsync(service, sessionId, "failed save retains marker");
            AssertWorkbook(batch, "failed save retains marker", saved: false, directory);
            Assert.Equal(path, batch.Execute((context, _) => context.Book.FullName), ignoreCase: true);
            var eventCount = 0;
            Excel.AppEvents_WorkbookBeforeSaveEventHandler cancelSave =
                (Excel.Workbook _, bool _, ref bool cancel) =>
                {
                    Interlocked.Increment(ref eventCount);
                    cancel = true;
                };
            batch.Execute((context, _) => context.App.WorkbookBeforeSave += cancelSave);
            var subscribed = true;
            cleanup.Add(() =>
            {
                if (subscribed)
                    batch.Execute((context, _) => context.App.WorkbookBeforeSave -= cancelSave);
            });
            var prompts = new List<string>();
            var notifications = new List<(string Title, string Message, ToolTipIcon Icon)>();
            var closes = new List<(string SessionId, bool Save, ServiceResponse Response)>();
            var shutdowns = 0;

            await CliServiceTrayTestHost.RunAsync(
                () => CreateTray(service, DialogResult.Yes, prompts, notifications, () => shutdowns++, closes),
                async tray =>
                {
                    await tray.ExitServiceAsync();
                    Assert.Equal(0, shutdowns);
                    var close = Assert.Single(closes);
                    Assert.Equal(sessionId, close.SessionId);
                    Assert.True(close.Save);
                    Assert.False(close.Response.Success);
                    Assert.Contains("not saved", close.Response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
                    var notification = Assert.Single(notifications);
                    Assert.Equal("Error", notification.Title);
                    Assert.Equal(ToolTipIcon.Error, notification.Icon);
                    Assert.Contains(close.Response.ErrorMessage!, notification.Message, StringComparison.Ordinal);
                    Assert.True(Volatile.Read(ref eventCount) > 0, "Excel never reached WorkbookBeforeSave.");
                    Assert.Same(batch, service.SessionManager.GetSession(sessionId));
                    AssertWorkbook(batch, "failed save retains marker", saved: false, directory);
                    RequireSuccess(await service.ProcessAsync(new ServiceRequest { Command = "session.list" }));
                    await WriteMarkerAsync(service, sessionId, "service still accepts edits");
                    AssertWorkbook(batch, "service still accepts edits", saved: false, directory);
                    await tray.ExitServiceAsync();
                });

            Assert.Equal(2, prompts.Count);
            Assert.Equal(2, closes.Count);
            Assert.All(closes, close => Assert.False(close.Response.Success));
            Assert.Equal(2, notifications.Count);
            Assert.Equal(0, shutdowns);
            AssertWorkbook(batch, "service still accepts edits", saved: false, directory);
            batch.Execute((context, _) => context.App.WorkbookBeforeSave -= cancelSave);
            subscribed = false;
            RequireSuccess(await CloseAsync(service, sessionId, save: false));
            var reopened = await OpenAsync(service, "session.open", path);
            AssertWorkbook(GetBatch(service, reopened), "saved baseline", saved: true, directory);
        });
    }

    [Theory]
    [InlineData(DialogResult.Yes)]
    [InlineData(DialogResult.No)]
    [InlineData(DialogResult.Cancel)]
    public async Task CloseAll_OnlyWritesConfirmedChoiceToBothWorkbooks(DialogResult choice)
    {
        await RunWithCleanupAsync(async (service, directory, cleanup) =>
        {
            var owner = new SessionManager();
            cleanup.Insert(cleanup.IndexOf(service.Dispose), owner.Dispose);
            var ownerId = owner.CreateSessionForNewFile(Path.Join(directory, "unlisted.xlsx"));
            cleanup.Insert(cleanup.IndexOf(service.Dispose), () => owner.CloseSession(ownerId, save: false));
            var neighbor = Assert.IsAssignableFrom<IExcelBatch>(owner.GetSession(ownerId));
            neighbor.Execute((context, _) => SetMarker(context.Book, "unlisted edits"));

            var paths = new[] { Path.Join(directory, "first.xlsx"), Path.Join(directory, "second.xlsx") };
            var first = await OpenAsync(service, "session.create", paths[0]);
            await WriteMarkerAsync(service, first, "saved first.xlsx");
            GetBatch(service, first).Save();
            var name = AddNeighbor(neighbor, "saved second.xlsx", paths[1]);
            cleanup.Insert(cleanup.IndexOf(service.Dispose), () => CloseNeighbor(neighbor, name));
            var discovered = await service.SessionManager.DiscoverOpenWorkbooksAsync(ProcessOf(neighbor));
            var selected = Assert.Single(discovered.Workbooks, book => book.ProcessId == neighbor.ExcelProcessId && book.Name == name);
            Assert.Equal(paths[1], selected.Location, ignoreCase: true);
            var attached = service.SessionManager.AttachWorkbook(selected.WorkbookId);
            var sessions = new[] { first, attached.SessionId };
            for (var index = 0; index < sessions.Length; index++)
                await WriteMarkerAsync(service, sessions[index], "edited " + Path.GetFileName(paths[index]));

            var notifications = new List<(string Title, string Message, ToolTipIcon Icon)>();
            var closes = new List<(string SessionId, bool Save, ServiceResponse Response)>();
            var prompts = new List<string>();
            var shutdowns = 0;
            await CliServiceTrayTestHost.RunAsync(
                () => CreateTray(service, choice, prompts, notifications, () => shutdowns++, closes, closeAll: true),
                tray => tray.CloseAllSessionsAsync());

            var prompt = Assert.Single(prompts);
            Assert.Contains("second.xlsx (attached)", prompt, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("unlisted.xlsx", prompt, StringComparison.OrdinalIgnoreCase);
            AssertWorkbook(neighbor, "unlisted edits", saved: false, directory);
            neighbor.Execute((context, _) =>
            {
                Excel.Workbooks? books = null;
                try
                {
                    books = context.App.Workbooks;
                    Assert.Equal(choice == DialogResult.Cancel ? 2 : 1, books.Count);
                }
                finally
                {
                    ComUtilities.Release(ref books);
                }
            });
            Assert.Equal(0, shutdowns);
            if (choice == DialogResult.Cancel)
            {
                Assert.Empty(notifications);
                Assert.Empty(closes);
                for (var i = 0; i < sessions.Length; i++)
                {
                    AssertWorkbook(GetBatch(service, sessions[i]), "edited " + Path.GetFileName(paths[i]), saved: false, directory);
                    RequireSuccess(await CloseAsync(service, sessions[i], save: false));
                }
            }
            else
            {
                Assert.Equal(ToolTipIcon.Info, Assert.Single(notifications).Icon);
                Assert.Equal(sessions.Order(), closes.Select(close => close.SessionId).Order());
                Assert.All(closes, close => Assert.Equal(choice == DialogResult.Yes, close.Save));
            }

            Assert.Empty(service.SessionManager.ActiveSessionIds);
            foreach (var path in paths)
            {
                var reopened = await OpenAsync(service, "session.open", path);
                var expected = (choice == DialogResult.Yes ? "edited " : "saved ") + Path.GetFileName(path);
                AssertWorkbook(GetBatch(service, reopened), expected, saved: true, directory);
                RequireSuccess(await CloseAsync(service, reopened, save: false));
            }
        });
    }

    [Theory]
    [InlineData(true, DialogResult.No)]
    [InlineData(true, DialogResult.Yes)]
    [InlineData(false, DialogResult.No)]
    [InlineData(false, DialogResult.Yes)]
    [InlineData(true, DialogResult.Yes, true)]
    [InlineData(false, DialogResult.Yes, true)]
    public async Task TrayClose_RefusesNativeSaveAsAfterConfirmation(bool attached, DialogResult choice, bool afterSave = false)
    {
        await RunWithCleanupAsync(async (service, directory, cleanup) =>
        {
            var original = Path.Join(directory, "before.xlsx");
            var newer = Path.Join(directory, "after.xlsx");
            string id;
            if (attached)
            {
                var owner = new SessionManager();
                cleanup.Insert(cleanup.IndexOf(service.Dispose), owner.Dispose);
                var neighborId = owner.CreateSessionForNewFile(Path.Join(directory, "neighbor.xlsx"));
                cleanup.Insert(cleanup.IndexOf(service.Dispose), () => owner.CloseSession(neighborId, save: false));
                var neighbor = Assert.IsAssignableFrom<IExcelBatch>(owner.GetSession(neighborId));
                var name = AddNeighbor(neighbor, "original", original);
                cleanup.Insert(cleanup.IndexOf(service.Dispose), () => CloseNeighbor(neighbor, name));
                cleanup.Insert(cleanup.IndexOf(service.Dispose), () => CloseNeighbor(neighbor, Path.GetFileName(newer)));
                var found = await service.SessionManager.DiscoverOpenWorkbooksAsync(ProcessOf(neighbor));
                var target = Assert.Single(found.Workbooks, book => book.ProcessId == neighbor.ExcelProcessId && book.Name == name);
                Assert.Equal(original, target.Location, ignoreCase: true);
                id = service.SessionManager.AttachWorkbook(target.WorkbookId).SessionId;
            }
            else
                id = await OpenAsync(service, "session.create", original);

            var batch = GetBatch(service, id);
            batch.Execute((context, _) => SetMarker(context.Book, "before save as"));
            string? prompt = null;
            ServiceResponse? response = null;
            var notices = new List<ToolTipIcon>();
            await CliServiceTrayTestHost.RunAsync(
                () => new CliServiceTray(() => service.SessionManager.GetActiveSessions(statusOnly: true),
                    async (session, save) =>
                    {
                        // Change location either before the worker runs or between its save and close.
                        void Rename() => batch.Execute((context, _) =>
                        {
                            context.Book.SaveAs(newer);
                            SetMarker(context.Book, "edits after save as");
                        });
                        if (afterSave)
                            service.SessionManager.BeforeCloseSessionHookForTests = Rename;
                        else
                            Rename();
                        try
                        {
                            response = await service.ProcessAsync(ServiceRequest.CloseFromTray(session, save));
                            return response;
                        }
                        finally
                        {
                            service.SessionManager.BeforeCloseSessionHookForTests = null;
                        }
                    },
                    _ => throw new InvalidOperationException("Unexpected shutdown"),
                    (message, _, _, _) =>
                    {
                        prompt = message;
                        return choice;
                    },
                    (_, _, icon) => notices.Add(icon)),
                tray => tray.CloseAllSessionsAsync());

            Assert.Contains("before.xlsx", prompt, StringComparison.OrdinalIgnoreCase);
            Assert.NotNull(response);
            Assert.False(response.Success, "The close was accepted after Excel changed the selected workbook location.");
            Assert.Contains("changed", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
            if (afterSave)
            {
                using var partial = JsonDocument.Parse(response.PartialState!);
                Assert.True(partial.RootElement.GetProperty("initialSaveConfirmed").GetBoolean());
            }
            Assert.NotEqual(ToolTipIcon.Info, Assert.Single(notices));
            Assert.Contains(id, service.SessionManager.ActiveSessionIds);
            AssertWorkbook(batch, "edits after save as", saved: false, directory);

            var identity = Assert.IsType<ExcelProcessIdentity>(service.SessionManager.GetSessionProcessIdentity(id));
            var rediscovered = await service.SessionManager.DiscoverOpenWorkbooksAsync(identity);
            Assert.Contains(rediscovered.Workbooks, entry =>
                string.Equals(newer, entry.Location, StringComparison.OrdinalIgnoreCase));
            var current = Assert.Single(service.SessionManager.GetActiveSessions(statusOnly: true), row => row.SessionId == id);
            Assert.Equal(newer, current.FilePath, ignoreCase: true);
            RequireSuccess(await service.ProcessAsync(ServiceRequest.CloseFromTray(current, save: false)));

            var verify = await OpenAsync(service, "session.open", newer);
            AssertWorkbook(GetBatch(service, verify), "before save as", saved: true, directory);
            RequireSuccess(await CloseAsync(service, verify, save: false));
            if (afterSave)
            {
                verify = await OpenAsync(service, "session.open", original);
                AssertWorkbook(GetBatch(service, verify), "before save as", saved: true, directory);
                RequireSuccess(await CloseAsync(service, verify, save: false));
            }
        });
    }

    private static CliServiceTray CreateTray(
        ExcelMcpService service,
        DialogResult choice,
        List<string> prompts,
        List<(string Title, string Message, ToolTipIcon Icon)> notifications,
        Action shutdown,
        List<(string SessionId, bool Save, ServiceResponse Response)>? closes = null,
        bool closeAll = false) =>
        new(() => service.SessionManager.GetActiveSessions(statusOnly: true),
            async (session, save) =>
            {
                var response = await service.ProcessAsync(ServiceRequest.CloseFromTray(session, save));
                closes?.Add((session.SessionId, save, response));
                return response;
            },
            prior =>
            {
                shutdown();
                return Task.FromResult(prior.ShutdownReport(service.RequestShutdown()));
            },
            (message, title, buttons, icon) =>
            {
                Assert.Equal(closeAll ? "Close All Sessions" : "Exit ExcelMCP CLI", title);
                Assert.Equal(MessageBoxButtons.YesNoCancel, buttons);
                Assert.Equal(closeAll ? MessageBoxIcon.Warning : MessageBoxIcon.Question, icon);
                prompts.Add(message);
                return choice;
            },
            (title, message, icon) => notifications.Add((title, message, icon)));

    private static async Task RunWithCleanupAsync(
        Func<ExcelMcpService, string, List<Action>, Task> test)
    {
        var directory = Path.Join(Path.GetTempPath(), $"CliServiceTrayExitTests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(directory);
        var service = new ExcelMcpService();
        // Cleanup runs in reverse. External owners are inserted before service.Dispose so
        // that discovery releases its COM references before those owners close Excel.
        using var exits = new TestRunExcelLeftoverCheck();
        SessionManager.ExcelProcessIdentityTracked += exits.Record;
        var cleanup = new List<Action>
        {
            () =>
            {
                if (exits.AllRecordedExited)
                    Directory.Delete(directory, recursive: true);
            },
            () =>
            {
                SessionManager.ExcelProcessIdentityTracked -= exits.Record;
                exits.VerifyExits();
            },
            service.Dispose,
            () => CloseOwnedTestSessions(service)
        };
        Exception? failure = null;
        try
        {
            await test(service, directory, cleanup);
        }
        catch (Exception ex)
        {
            failure = ex;
        }
        finally
        {
            for (var index = cleanup.Count - 1; index >= 0; index--)
            {
                try
                {
                    cleanup[index]();
                }
                catch (Exception ex)
                {
                    failure = failure is null ? ex : new AggregateException(failure, ex);
                }
            }
        }
        if (failure is not null)
            ExceptionDispatchInfo.Capture(failure).Throw();
    }

    private static void CloseOwnedTestSessions(ExcelMcpService service)
    {
        if (!service.SessionManager.ActiveSessionIds.Any())
            return;
        var sessions = service.SessionManager.GetActiveSessions(statusOnly: true).Where(session => !session.IsAttached);
        Exception? failure = null;
        foreach (var session in sessions)
        {
            try
            {
                service.SessionManager.CloseSession(session.SessionId, save: false);
            }
            catch (Exception ex)
            {
                failure = failure is null ? ex : new AggregateException(failure, ex);
            }
        }
        if (failure is not null)
            ExceptionDispatchInfo.Capture(failure).Throw();
    }

    private static async Task<string> OpenAsync(ExcelMcpService service, string command, string path)
    {
        var response = await service.ProcessAsync(new ServiceRequest
        {
            Command = command,
            Args = JsonSerializer.Serialize(new { filePath = path })
        });
        RequireSuccess(response);
        using var result = JsonDocument.Parse(response.Result!);
        var sessionId = result.RootElement.GetProperty("sessionId").GetString();
        Assert.False(string.IsNullOrWhiteSpace(sessionId));
        return sessionId!;
    }

    private static Task<ServiceResponse> CloseAsync(ExcelMcpService service, string sessionId, bool save) =>
        service.ProcessAsync(new ServiceRequest
        {
            Command = "session.close",
            SessionId = sessionId,
            Args = JsonSerializer.Serialize(new { save })
        });

    private static async Task WriteMarkerAsync(ExcelMcpService service, string sessionId, string marker)
    {
        RequireSuccess(await service.ProcessAsync(new ServiceRequest
        {
            Command = "range.set-values",
            SessionId = sessionId,
            Args = JsonSerializer.Serialize(new
            {
                sheetName = "Sheet1",
                rangeAddress = "A1",
                overwritePolicy = "allow",
                values = new object?[][] { [marker] }
            })
        }));
    }

    private static IExcelBatch GetBatch(ExcelMcpService service, string sessionId) =>
        Assert.IsAssignableFrom<IExcelBatch>(service.SessionManager.GetSession(sessionId));

    private static void RequireSuccess(ServiceResponse response)
    {
        Assert.True(response.Success, response.ErrorMessage);
        Assert.True(string.IsNullOrEmpty(response.ErrorMessage), response.ErrorMessage);
    }

    private static void AssertWorkbook(IExcelBatch batch, string marker, bool saved, string path) =>
        batch.Execute((context, _) =>
        {
            Assert.Equal(marker, ReadMarker(context.Book));
            Assert.Equal(saved, context.Book.Saved);
            Assert.Equal(path, context.Book.Path, ignoreCase: true);
        });

    private static string? ReadMarker(Excel.Workbook workbook)
    {
        Excel.Sheets? sheets = null;
        Excel.Worksheet? sheet = null;
        Excel.Range? cell = null;
        try
        {
            sheets = workbook.Worksheets;
            sheet = (Excel.Worksheet)sheets[1];
            cell = sheet.Range["A1"];
            return cell.Value2 as string;
        }
        finally
        {
            ComUtilities.Release(ref cell);
            ComUtilities.Release(ref sheet);
            ComUtilities.Release(ref sheets);
        }
    }

    private static void SetMarker(Excel.Workbook workbook, string marker)
    {
        Excel.Sheets? sheets = null;
        Excel.Worksheet? sheet = null;
        Excel.Range? cell = null;
        try
        {
            sheets = workbook.Worksheets;
            sheet = (Excel.Worksheet)sheets[1];
            cell = sheet.Range["A1"];
            cell.Value2 = marker;
        }
        finally
        {
            ComUtilities.Release(ref cell);
            ComUtilities.Release(ref sheet);
            ComUtilities.Release(ref sheets);
        }
    }

    private static ExcelProcessIdentity ProcessOf(IExcelBatch original) =>
        Assert.IsType<ExcelProcessIdentity>(Assert.IsType<ExcelBatch>(original).ProcessIdentity);

    private static (string SessionId, IExcelBatch Batch) AttachRetainedWorkbook(
        SessionManager observer, IExcelBatch original, string name)
    {
        var existing = observer.GetActiveSessions(statusOnly: true)
            .SingleOrDefault(session => session.WorkbookName == name);
        if (existing is not null)
            return (existing.SessionId, Assert.IsAssignableFrom<IExcelBatch>(observer.GetSession(existing.SessionId)));
        var discovery = observer.DiscoverOpenWorkbooksAsync(ProcessOf(original)).GetAwaiter().GetResult();
        var selection = Assert.Single(discovery.Workbooks, book =>
            book.Name == name && book.ProcessId == original.ExcelProcessId);
        var attached = observer.AttachWorkbook(selection.WorkbookId);
        return (attached.SessionId, Assert.IsAssignableFrom<IExcelBatch>(observer.GetSession(attached.SessionId)));
    }

    private static void CloseRetainedWorkbook(SessionManager observer, IExcelBatch original, string name)
    {
        if (!original.IsExcelProcessAlive())
            return;
        var existing = observer.GetActiveSessions(statusOnly: true)
            .SingleOrDefault(session => session.WorkbookName == name);
        if (existing is not null)
        {
            observer.CloseSession(existing.SessionId, save: false);
            return;
        }
        var discovery = observer.DiscoverOpenWorkbooksAsync(ProcessOf(original)).GetAwaiter().GetResult();
        var selection = discovery.Workbooks.SingleOrDefault(book =>
            book.Name == name && book.ProcessId == original.ExcelProcessId);
        if (selection is not null)
        {
            var attached = observer.AttachWorkbook(selection.WorkbookId);
            observer.CloseSession(attached.SessionId, save: false);
        }
    }

    private static string AddNeighbor(IExcelBatch owner, string marker, string? path = null) =>
        owner.Execute((context, _) =>
        {
            Excel.Workbooks? books = null;
            Excel.Workbook? book = null;
            try
            {
                books = context.App.Workbooks;
                book = books.Add();
                SetMarker(book, marker);
                if (path is not null)
                    book.SaveAs(path, Excel.XlFileFormat.xlOpenXMLWorkbook);
                return book.Name;
            }
            catch (Exception setup)
            {
                try
                {
                    book?.Close(SaveChanges: false);
                }
                catch (Exception cleanup)
                {
                    throw new AggregateException(setup, cleanup);
                }
                throw;
            }
            finally
            {
                ComUtilities.Release(ref book);
                ComUtilities.Release(ref books);
            }
        });

    private static void CloseNeighbor(IExcelBatch owner, string name) =>
        owner.Execute((context, _) =>
        {
            Excel.Workbooks? books = null;
            Excel.Workbook? book = null;
            try
            {
                books = context.App.Workbooks;
                for (var index = 1; index <= books.Count; index++)
                {
                    book = books[index];
                    if (book.Name == name)
                    {
                        book.Close(SaveChanges: false);
                        return;
                    }
                    ComUtilities.Release(ref book);
                }
            }
            finally
            {
                ComUtilities.Release(ref book);
                ComUtilities.Release(ref books);
            }
        });
}
