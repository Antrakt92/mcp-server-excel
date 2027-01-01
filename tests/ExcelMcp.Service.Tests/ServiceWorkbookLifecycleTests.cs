using System.Collections.Concurrent;
using System.Runtime.ExceptionServices;
using System.Text.Json;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Service.Workers;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Service.Tests;

[Collection("ServiceWorkflow")]
[Trait("Layer", "Service")]
[Trait("Category", "Integration")]
[Trait("Feature", "Session")]
[Trait("Speed", "Medium")]
[Trait("RequiresExcel", "true")]
public sealed partial class ServiceWorkbookLifecycleTests
{
    private static readonly bool[] CloseSaveModes = [true, false];
    private static readonly string[] CloseTimingStages =
    [
        "session-close", "readiness", "discovery-release", "save", "session-teardown",
        "workbook-close", "workbook-release", "excel-quit", "application-release", "excel-thread-exit"
    ];

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task PersistentFixture_TemplateFailure_ReportsRunningProcessWithoutStoppingIt(bool creationThrows)
    {
        // A short-lived stand-in for Excel: it outlives the fixture's 15-second exit wait, then ends by itself.
        using var process = System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("pwsh")
        {
            ArgumentList = { "-NoProfile", "-Command", "Start-Sleep -Seconds 25" },
            UseShellExecute = false,
            CreateNoWindow = true
        })!;
        var original = new InvalidOperationException("Template creation failed.");
        ExcelProcessIdentity? identity = null;
        var fixture = new FailingTemplateFixture(_ =>
        {
            identity = SessionManager.TrackExcelProcessIdentity(process.Id);
            Assert.NotNull(identity);
            if (creationThrows)
                throw original;
        });
        try
        {
            var failure = await Assert.ThrowsAnyAsync<Exception>(fixture.InitializeAsync);
            Assert.Equal(0, fixture.ExcelLaunchCount);
            var ownedIdentity = Assert.IsType<ExcelProcessIdentity>(identity);
            Assert.True(OwnedProcessGuard.MatchesLiveProcess(ownedIdentity));
            if (creationThrows)
                Assert.Contains(original, Assert.IsType<AggregateException>(failure).Flatten().InnerExceptions);
            Assert.Contains("Excel is still running after shutdown", failure.ToString());
        }
        finally
        {
            if (identity is { } owned)
                SessionManager.UntrackExcelProcess(owned);
            await fixture.DisposeAsync();
        }
    }

    private sealed class FailingTemplateFixture(Action<string> createWorkbook) :
        PersistentServiceWorkbookFixture(createWorkbook);

    [Fact]
    public async Task PersistentFixture_TracksProcessWhileReopenBlocked()
    {
        var fixture = new PersistentServiceWorkbookFixture();
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        Task? reopening = null;
        Exception? failure = null;
        try
        {
            await fixture.InitializeAsync();
            Assert.Equal(1, fixture.ExcelLaunchCount);
            ExcelBatch.BeforeWorkbookOpenHook = (path, _) =>
            {
                if (!string.Equals(path, fixture.WorkbookPath, StringComparison.OrdinalIgnoreCase))
                {
                    return;
                }

                entered.Set();
                if (!release.Wait(TimeSpan.FromSeconds(10)))
                {
                    throw new TimeoutException("Test did not release the blocked reopen.");
                }
            };

            reopening = Task.Run(fixture.SaveAndReopenAsync);
            var reopenTimeout = ComInteropConstants.DefaultOperationTimeout
                + ProcessTerminationPolicy.NormalShutdownBudget
                + ComInteropConstants.DefaultOperationTimeout
                + TimeSpan.FromSeconds(15);
            Assert.True(entered.Wait(reopenTimeout),
                $"Reopen did not reach Excel within {reopenTimeout}.");
            Assert.Equal(2, fixture.ExcelLaunchCount);
        }
        catch (Exception ex)
        {
            failure = ex;
        }
        finally
        {
            release.Set();
            ExcelBatch.BeforeWorkbookOpenHook = null;
            try
            {
                if (reopening is not null)
                {
                    await reopening;
                }
            }
            catch (Exception ex)
            {
                failure = PersistentServiceCleanupFailures.Combine(failure, ex);
            }
            finally
            {
                var cleanup = await Record.ExceptionAsync(fixture.DisposeAsync);
                if (cleanup is not null)
                {
                    failure = PersistentServiceCleanupFailures.Combine(failure, cleanup);
                }
            }
        }

        if (failure is not null)
        {
            ExceptionDispatchInfo.Capture(failure).Throw();
        }
    }

    [Theory]
    [InlineData("connection.list")]
    [InlineData("connection.get-properties")]
    [InlineData("connection.get-refresh-status")]
    [InlineData("connection.set-properties")]
    [InlineData("connection.refresh")]
    public async Task ExternalOlap_UnavailableBackgroundSetting_DoesNotBreakMetadata(string command)
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var session = await CreateSessionAsync(service, Path.Join(directory, "olap-metadata.xlsx"));
            sessions[session] = 0;
            var batch = Assert.IsAssignableFrom<IExcelBatch>(service.SessionManager.GetSession(session));
            batch.Execute((context, _) =>
            {
                Excel.Connections? connections = null;
                Excel.WorkbookConnection? connection = null;
                Excel.OLEDBConnection? oledb = null;
                try
                {
                    connections = context.Book.Connections;
                    connection = connections.Add2("OlapFixture", "Local metadata fixture",
                        "OLEDB;Provider=MSOLAP.8;Data Source=localhost;Initial Catalog=Fixture;Connect Timeout=1;",
                        "Model", Excel.XlCmdType.xlCmdCube, false, false);
                    oledb = connection.OLEDBConnection;
                    Assert.True(oledb.OLAP);
                }
                finally
                {
                    ComUtilities.Release(ref oledb);
                    ComUtilities.Release(ref connection);
                    ComUtilities.Release(ref connections);
                }
            });

            var response = await service.ProcessAsync(new ServiceRequest
            {
                Command = command,
                SessionId = session,
                Args = command switch
                {
                    "connection.list" => null,
                    "connection.set-properties" =>
                        """{"connectionName":"OlapFixture","description":"Should not change","backgroundQuery":true}""",
                    _ => """{"connectionName":"OlapFixture"}"""
                }
            });
            if (command == "connection.refresh")
            {
                // This connection has no load target; it proves capability handling, not server data refresh.
                RequireSuccess(response);
                var status = await service.ProcessAsync(new ServiceRequest
                {
                    Command = "connection.get-refresh-status",
                    SessionId = session,
                    Args = """{"connectionName":"OlapFixture"}"""
                });
                RequireSuccess(status);
                using var state = JsonDocument.Parse(status.Result!);
                Assert.True(state.RootElement.GetProperty("supportsRefreshStatus").GetBoolean());
                Assert.False(state.RootElement.GetProperty("isRefreshing").GetBoolean());
                return;
            }
            if (command == "connection.set-properties")
            {
                Assert.False(response.Success);
                Assert.Equal("InvalidInput", response.ErrorCategory);
                Assert.Contains("OLAP", response.ErrorMessage, StringComparison.Ordinal);
                batch.Execute((context, _) =>
                {
                    Excel.Connections? connections = null;
                    Excel.WorkbookConnection? connection = null;
                    try
                    {
                        connections = context.Book.Connections;
                        connection = connections.Item("OlapFixture");
                        Assert.Equal("Local metadata fixture", connection.Description);
                    }
                    finally
                    {
                        ComUtilities.Release(ref connection);
                        ComUtilities.Release(ref connections);
                    }
                });
                var synchronous = await service.ProcessAsync(new ServiceRequest
                {
                    Command = command,
                    SessionId = session,
                    Args = """{"connectionName":"OlapFixture","backgroundQuery":false,"description":"Synchronous OLAP"}"""
                });
                RequireSuccess(synchronous);
                return;
            }
            RequireSuccess(response);
            using var json = JsonDocument.Parse(response.Result!);
            var metadata = command == "connection.list"
                ? Assert.Single(json.RootElement.GetProperty("connections").EnumerateArray())
                : json.RootElement;
            if (command == "connection.get-refresh-status")
            {
                Assert.True(metadata.GetProperty("supportsRefreshStatus").GetBoolean());
                Assert.False(metadata.GetProperty("isRefreshing").GetBoolean());
            }
            else
            {
                Assert.False(metadata.GetProperty("backgroundQuery").GetBoolean());
            }
            if (command == "connection.list")
            {
                Assert.Equal("OlapFixture", metadata.GetProperty("name").GetString());
                if (metadata.TryGetProperty("lastRefresh", out var refreshed))
                    Assert.Equal(JsonValueKind.Null, refreshed.ValueKind);
            }
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ExcelStartedRefresh_BlocksCloseAndSave_UntilNewValuesCanBePersisted(bool backgroundQuery)
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var path = Path.Join(directory, "background-refresh.xlsx");
            var session = await CreateSessionAsync(service, path);
            sessions[session] = 0;
            var created = await service.ProcessAsync(new ServiceRequest
            {
                Command = "powerquery.create",
                SessionId = session,
                Args = """{"queryName":"DelayedLoad","mCode":"#table({\"Marker\"}, {{\"Before\"}})","loadDestination":"worksheet","targetSheet":"DelayedLoad"}"""
            });
            RequireSuccess(created);
            var updated = await service.ProcessAsync(new ServiceRequest
            {
                Command = "powerquery.update",
                SessionId = session,
                Args = """{"queryName":"DelayedLoad","mCode":"Function.InvokeAfter(() => #table({\"Marker\"}, {{\"After\"}}), #duration(0,0,0,12))","refresh":false}"""
            });
            RequireSuccess(updated);
            await WriteMarkerAsync(service, session, "Unsaved edit");
            var batch = Assert.IsAssignableFrom<IExcelBatch>(service.SessionManager.GetSession(session));
            Assert.False(batch.Execute((context, _) => context.Book.Saved));
            using var refreshEntered = new ManualResetEventSlim();
            string? refreshConnectionName = null;
            var refreshTask = Task.Run(() => batch.Execute((context, _) =>
            {
                Excel.Sheets? sheets = null;
                Excel.Worksheet? sheet = null;
                Excel.ListObjects? tables = null;
                Excel.ListObject? table = null;
                Excel.QueryTable? query = null;
                Excel.WorkbookConnection? connection = null;
                try
                {
                    sheets = context.Book.Worksheets;
                    sheet = (Excel.Worksheet)sheets["DelayedLoad"];
                    tables = sheet.ListObjects;
                    table = tables[1];
                    query = table.QueryTable;
                    connection = query.WorkbookConnection;
                    refreshConnectionName = connection.Name;
                    refreshEntered.Set();
                    Assert.True(query.Refresh(backgroundQuery));
                    if (backgroundQuery)
                    {
                        Assert.True(query.Refreshing, "The native background query must still be running.");
                    }
                }
                finally
                {
                    ComUtilities.Release(ref connection);
                    ComUtilities.Release(ref query);
                    ComUtilities.Release(ref table);
                    ComUtilities.Release(ref tables);
                    ComUtilities.Release(ref sheet);
                    ComUtilities.Release(ref sheets);
                }
            }));
            Assert.True(refreshEntered.Wait(TimeSpan.FromSeconds(10)), "Native refresh did not start.");
            if (backgroundQuery)
            {
                await refreshTask.WaitAsync(TimeSpan.FromSeconds(10));
                Assert.NotEqual(WorkbookRefreshState.Ready,
                    Assert.IsAssignableFrom<IExcelBatchRefreshState>(batch).GetRefreshState());
            }
            else
            {
                Assert.False(refreshTask.IsCompleted, "The delayed native refresh already completed.");
            }
            try
            {
                Assert.Equal(0, service.SessionManager.GetActiveOperationCount(session));
                var guardTimer = System.Diagnostics.Stopwatch.StartNew();
                var list = await service.ProcessAsync(new ServiceRequest { Command = "session.list" });
                RequireSuccess(list);
                using var json = JsonDocument.Parse(list.Result!);
                var listed = Assert.Single(json.RootElement.GetProperty("sessions").EnumerateArray());
                Assert.False(listed.GetProperty("canClose").GetBoolean());
                foreach (var save in CloseSaveModes)
                {
                    var rejected = await service.ProcessAsync(new ServiceRequest
                    {
                        Command = "session.close",
                        SessionId = session,
                        Args = JsonSerializer.Serialize(new { save }, ServiceProtocol.JsonOptions)
                    });
                    Assert.False(rejected.Success);
                    Assert.Contains("refresh", rejected.ErrorMessage, StringComparison.OrdinalIgnoreCase);
                    Assert.Same(batch, service.SessionManager.GetSession(session));
                }
                var saveFailure = Assert.Throws<ExcelBusyException>(() => batch.Save());
                Assert.Contains(backgroundQuery ? "refresh" : "pending", saveFailure.Message,
                    StringComparison.OrdinalIgnoreCase);
                Assert.False(batch.HasTimedOutOperation);
                Assert.True(guardTimer.Elapsed < TimeSpan.FromSeconds(5),
                    "Status, rejected close, and rejected save must not wait behind the long refresh.");
                var saveAsPath = Path.Join(directory, "must-not-save-during-refresh.xlsx");
                var saveAs = await service.ProcessAsync(new ServiceRequest
                {
                    Command = "workbook.save-as",
                    SessionId = session,
                    Args = JsonSerializer.Serialize(new { targetPath = saveAsPath }, ServiceProtocol.JsonOptions)
                });
                Assert.False(saveAs.Success);
                Assert.Equal("Busy", saveAs.ErrorCategory);
                Assert.False(File.Exists(saveAsPath));
                Assert.Equal(path, batch.WorkbookPath);
                var status = await service.ProcessAsync(new ServiceRequest
                {
                    Command = "connection.get-refresh-status",
                    SessionId = session,
                    Args = JsonSerializer.Serialize(
                        new { connectionName = refreshConnectionName }, ServiceProtocol.JsonOptions)
                });
                if (backgroundQuery)
                {
                    RequireSuccess(status);
                    using var state = JsonDocument.Parse(status.Result!);
                    Assert.True(state.RootElement.GetProperty("isRefreshing").GetBoolean());
                }
                else
                {
                    Assert.False(status.Success);
                    Assert.Equal("Busy", status.ErrorCategory);
                    var cancel = await service.ProcessAsync(new ServiceRequest
                    {
                        Command = "connection.cancel-refresh",
                        SessionId = session,
                        Args = JsonSerializer.Serialize(
                            new { connectionName = refreshConnectionName }, ServiceProtocol.JsonOptions)
                    });
                    Assert.False(cancel.Success);
                    Assert.Equal("Busy", cancel.ErrorCategory);
                }
                Assert.False(batch.HasTimedOutOperation);
                Assert.True(guardTimer.Elapsed < TimeSpan.FromSeconds(5),
                    "Save As and refresh controls must also reject busy access promptly.");
            }
            finally
            {
                await refreshTask.WaitAsync(TimeSpan.FromMinutes(1));
                if (backgroundQuery)
                {
                    var refreshState = Assert.IsAssignableFrom<IExcelBatchRefreshState>(batch);
                    var deadline = DateTime.UtcNow.AddMinutes(1);
                    while (refreshState.GetRefreshState() != WorkbookRefreshState.Ready && DateTime.UtcNow < deadline)
                    {
                        await Task.Delay(250);
                    }
                    Assert.Equal(WorkbookRefreshState.Ready, refreshState.GetRefreshState());
                }
            }

            Assert.False(batch.Execute((context, _) => context.Book.Saved));
            Assert.Equal("After", await ReadMarkerAsync(service, session, "DelayedLoad", "A2"));
            Assert.Equal("Unsaved edit", await ReadMarkerAsync(service, session));
            await CloseSessionAsync(service, session, save: true);
            sessions.TryRemove(session, out _);
            var reopened = await OpenSessionAsync(service, path);
            sessions[reopened] = 0;
            Assert.Equal("After", await ReadMarkerAsync(service, reopened, "DelayedLoad", "A2"));
            Assert.Equal("Unsaved edit", await ReadMarkerAsync(service, reopened));
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task RefreshStartsAfterClosePreflight_RetainsUsableSessionAndPersistsRetry(bool save)
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var path = Path.Join(directory, "late-close-refresh.xlsx");
            var session = await CreateSessionAsync(service, path);
            sessions[session] = 0;
            await WriteMarkerAsync(service, session, "Before refused close");
            RequireSuccess(await service.ProcessAsync(new ServiceRequest
            {
                Command = "powerquery.create",
                SessionId = session,
                Args = """{"queryName":"LateRefresh","mCode":"#table({\"Marker\"}, {{\"Before\"}})","loadDestination":"worksheet","targetSheet":"LateRefresh"}"""
            }));
            RequireSuccess(await service.ProcessAsync(new ServiceRequest
            {
                Command = "powerquery.update",
                SessionId = session,
                Args = """{"queryName":"LateRefresh","mCode":"Function.InvokeAfter(() => #table({\"Marker\"}, {{\"After\"}}), #duration(0,0,0,12))","refresh":false}"""
            }));
            var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(session));
            var refreshStarted = false;
            service.SessionManager.BeforeCloseSessionHookForTests = () =>
                batch.Execute((context, _) =>
                {
                    Excel.Sheets? sheets = null;
                    Excel.Worksheet? sheet = null;
                    Excel.ListObjects? tables = null;
                    Excel.ListObject? table = null;
                    Excel.QueryTable? query = null;
                    try
                    {
                        sheets = context.Book.Worksheets;
                        sheet = (Excel.Worksheet)sheets["LateRefresh"];
                        tables = sheet.ListObjects;
                        table = tables[1];
                        query = table.QueryTable;
                        Assert.True(query.Refresh(true));
                        Assert.True(query.Refreshing, "Native refresh must start after close preflight.");
                        refreshStarted = true;
                    }
                    finally
                    {
                        ComUtilities.Release(ref query);
                        ComUtilities.Release(ref table);
                        ComUtilities.Release(ref tables);
                        ComUtilities.Release(ref sheet);
                        ComUtilities.Release(ref sheets);
                    }
                });
            try
            {
                var response = await service.ProcessAsync(new ServiceRequest
                {
                    Command = "session.close",
                    SessionId = session,
                    Args = JsonSerializer.Serialize(new { save }, ServiceProtocol.JsonOptions)
                });
                Assert.True(refreshStarted);
                Assert.False(response.Success);
                Assert.Equal("Busy", response.ErrorCategory);
                Assert.Same(batch, service.SessionManager.GetSession(session));
                Assert.False(batch.HasTimedOutOperation);
                Assert.True(batch.IsExcelProcessAlive());
                Assert.True(service.SessionManager.TryGetFilePath(session, out var retainedPath));
                Assert.Equal(path, retainedPath);
                Assert.Equal("Before refused close", await ReadMarkerAsync(service, session));
                await WriteMarkerAsync(service, session, "Usable after refused close");
            }
            finally
            {
                service.SessionManager.BeforeCloseSessionHookForTests = null;
                if (service.SessionManager.GetSession(session) != null)
                {
                    var deadline = DateTime.UtcNow.AddMinutes(1);
                    while (batch.GetRefreshState() != WorkbookRefreshState.Ready && DateTime.UtcNow < deadline)
                        await Task.Delay(250);
                    Assert.Equal(WorkbookRefreshState.Ready, batch.GetRefreshState());
                }
            }
            Assert.Equal("After", await ReadMarkerAsync(service, session, "LateRefresh", "A2"));
            await CloseSessionAsync(service, session, save: true);
            sessions.TryRemove(session, out _);
            var reopened = await OpenSessionAsync(service, path);
            sessions[reopened] = 0;
            Assert.Equal("Usable after refused close", await ReadMarkerAsync(service, reopened));
            Assert.Equal("After", await ReadMarkerAsync(service, reopened, "LateRefresh", "A2"));
        });
    }

    [Fact]
    public async Task GetInfo_ReturnsNativeAutoSaveStatus()
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var session = await CreateSessionAsync(service, Path.Join(directory, "autosave.xlsx"));
            sessions[session] = 0;
            var batch = service.SessionManager.GetSession(session);
            Assert.NotNull(batch);
            var nativeAutoSave = batch.Execute((context, _) => context.Book.AutoSaveOn);

            var response = await service.ProcessAsync(new ServiceRequest
            {
                Command = "workbook.get-info",
                SessionId = session
            });
            RequireSuccess(response);
            using var json = JsonDocument.Parse(response.Result!);
            Assert.True(json.RootElement.TryGetProperty("autoSaveOn", out var autoSave));
            Assert.Equal(nativeAutoSave, autoSave.GetBoolean());
        });
    }

    [Theory]
    [InlineData("create", false)]
    [InlineData("create", true)]
    [InlineData("open", false)]
    [InlineData("open", true)]
    public async Task CreateAndOpen_ListReportsRequestedVisibilityAndCloseState(
        string action,
        bool show)
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var workbookPath = Path.Join(directory, $"{action}-{show}.xlsx");
            if (action == "open")
            {
                File.Copy(
                    Path.Join(AppContext.BaseDirectory, "TestFiles", "batch-test-static.xlsx"),
                    workbookPath);
            }

            var sessionId = action == "create"
                ? await CreateSessionAsync(service, workbookPath, show)
                : await OpenSessionAsync(service, workbookPath, show);
            sessions[sessionId] = 0;
            var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(sessionId));
            var firstInspection = 1;
            batch.BeforeRefreshStateReadHookForTests = () =>
            {
                if (Interlocked.Exchange(ref firstInspection, 0) == 1)
                    Thread.Sleep(TimeSpan.FromSeconds(1));
            };

            var list = await WaitForSettledSessionListAsync(service, sessionId);
            using var result = JsonDocument.Parse(list);
            var session = Assert.Single(
                result.RootElement.GetProperty("sessions").EnumerateArray(),
                item => item.GetProperty("sessionId").GetString() == sessionId);
            batch.BeforeRefreshStateReadHookForTests = null;
            Assert.Equal("ready", session.GetProperty("excelState").GetString());
            Assert.Equal(show, session.GetProperty("isExcelVisible").GetBoolean());
            Assert.Equal(0, session.GetProperty("activeOperations").GetInt32());
            Assert.True(session.GetProperty("canClose").GetBoolean());
            await CloseSessionAsync(service, sessionId, save: false);
            sessions.TryRemove(sessionId, out _);
            await AssertSessionIdsAsync(service);
        });
    }

    [Fact]
    public async Task SaveCloseReopen_PersistsMarkerInNewSession()
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var workbookPath = Path.Join(directory, "persist.xlsx");
            var sessionId = await CreateSessionAsync(service, workbookPath);
            sessions[sessionId] = 0;
            await WriteMarkerAsync(service, sessionId, "Persisted");
            Assert.Equal("Persisted", await ReadMarkerAsync(service, sessionId));
            var identity = Assert.IsType<ExcelProcessIdentity>(
                service.SessionManager.GetSessionProcessIdentity(sessionId));
            var closed = await CloseSessionAsync(service, sessionId, save: true);
            sessions.TryRemove(sessionId, out _);
            await AssertSessionIdsAsync(service);
            Assert.DoesNotContain(identity, SessionManager.GetTrackedExcelProcesses());
            Assert.True(SpinWait.SpinUntil(() => OwnedProcessGuard.TryConfirmExited(identity),
                TimeSpan.FromSeconds(15)), $"Excel {identity} did not exit naturally.");

            Assert.NotNull(closed.Result);
            using var result = JsonDocument.Parse(closed.Result);
            var timings = result.RootElement.GetProperty("closeTimingsMs");
            Assert.Equal(CloseTimingStages.Order(),
                timings.EnumerateObject().Select(property => property.Name).Order());
            Assert.All(timings.EnumerateObject(), timing => Assert.True(timing.Value.GetDouble() >= 0, timing.Name));
            Assert.True(timings.GetProperty("save").GetDouble() > 0);
            Assert.True(timings.GetProperty("session-close").GetDouble()
                >= timings.GetProperty("session-teardown").GetDouble());

            var reopenedSessionId = await OpenSessionAsync(service, workbookPath);
            sessions[reopenedSessionId] = 0;
            Assert.NotEqual(sessionId, reopenedSessionId);
            Assert.Equal("Persisted", await ReadMarkerAsync(service, reopenedSessionId));
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task DelayedReadinessFailure_IsReportedOnlyForItsOperation(bool runNewOperation)
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var session = await CreateSessionAsync(service, Path.Join(directory, "readiness-failure.xlsx"));
            sessions[session] = 0;
            var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(session));
            using var release = new ManualResetEventSlim();
            using var inspectionStarted = new ManualResetEventSlim();
            const string probeFailure = "fixture readiness probe failed";
            batch.BeforeRefreshStateReadHookForTests = () =>
            {
                inspectionStarted.Set();
                Assert.True(release.Wait(TimeSpan.FromSeconds(10)));
                throw new InvalidOperationException(probeFailure);
            };

            try
            {
                var first = await service.ProcessAsync(new ServiceRequest { Command = "session.list" });
                RequireSuccess(first);
                using var listing = JsonDocument.Parse(first.Result!);
                var pending = Assert.Single(listing.RootElement.GetProperty("sessions").EnumerateArray());
                Assert.Equal("unknown", pending.GetProperty("excelState").GetString());
                Assert.False(pending.GetProperty("canClose").GetBoolean());
                Assert.True(inspectionStarted.Wait(TimeSpan.FromSeconds(10)));
                batch.BeforeRefreshStateReadHookForTests = null;
                release.Set();

                if (runNewOperation)
                {
                    var originalOperation = batch.OperationStatus.StartedAtUtc;
                    Assert.True(batch.Execute((context, _) => context.Book.Saved));
                    Assert.NotEqual(originalOperation, batch.OperationStatus.StartedAtUtc);
                }

                using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(10));
                while (true)
                {
                    deadline.Token.ThrowIfCancellationRequested();
                    var result = await service.ProcessAsync(new ServiceRequest { Command = "session.list" });
                    if (!runNewOperation && !result.Success)
                    {
                        Assert.Contains(probeFailure, result.ErrorMessage, StringComparison.Ordinal);
                        break;
                    }
                    RequireSuccess(result);
                    using var state = JsonDocument.Parse(result.Result!);
                    var entry = Assert.Single(state.RootElement.GetProperty("sessions").EnumerateArray());
                    if (entry.GetProperty("canClose").GetBoolean())
                    {
                        Assert.True(runNewOperation, "The current probe failure was lost.");
                        Assert.Equal("ready", entry.GetProperty("excelState").GetString());
                        break;
                    }
                    await Task.Delay(20, deadline.Token);
                }
            }
            finally
            {
                batch.BeforeRefreshStateReadHookForTests = null;
                release.Set();
            }

            await CloseSessionAsync(service, session, save: false);
            sessions.TryRemove(session, out _);
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task SlowReadinessInspection_AllowsSaveAndCloseWithPersistedEdits(bool saveAs)
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var path = Path.Join(directory, "slow-readiness.xlsx");
            var targetPath = Path.Join(directory, "slow-readiness-saved-as.xlsx");
            var session = await CreateSessionAsync(service, path);
            sessions[session] = 0;
            await WriteMarkerAsync(service, session, "Slow inspection persisted");
            var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(session));
            var inspections = 0;
            batch.BeforeRefreshStateReadHookForTests = () =>
            {
                Interlocked.Increment(ref inspections);
                Thread.Sleep(TimeSpan.FromSeconds(1.5));
            };
            try
            {
                Assert.Equal(WorkbookRefreshState.Unknown, batch.GetRefreshState());
                Assert.False(service.SessionManager.ValidateClose(session).CanClose);
                Assert.True(SpinWait.SpinUntil(
                    () => service.SessionManager.ValidateClose(session).CanClose,
                    TimeSpan.FromSeconds(10)));
                if (saveAs)
                {
                    var response = await service.ProcessAsync(new ServiceRequest
                    {
                        Command = "workbook.save-as",
                        SessionId = session,
                        Args = JsonSerializer.Serialize(new { targetPath }, ServiceProtocol.JsonOptions)
                    });
                    RequireSuccess(response);
                    Assert.Equal(targetPath, batch.WorkbookPath, ignoreCase: true);
                    Assert.True(batch.Execute((context, _) => context.Book.Saved));
                }
                var inspectionsBeforeClose = Volatile.Read(ref inspections);
                await CloseSessionAsync(service, session, save: !saveAs);
                sessions.TryRemove(session, out _);
                Assert.True(inspections > inspectionsBeforeClose, "Close must inspect actual Excel readiness.");
                Assert.False(batch.HasTimedOutOperation);
            }
            finally
            {
                batch.BeforeRefreshStateReadHookForTests = null;
                if (service.SessionManager.GetSession(session) is not null)
                    batch.Execute((_, _) => 0);
            }

            var reopened = await OpenSessionAsync(service, saveAs ? targetPath : path);
            sessions[reopened] = 0;
            Assert.Equal("Slow inspection persisted", await ReadMarkerAsync(service, reopened));
        });
    }

    [Theory]
    [InlineData("range.set-values")]
    [InlineData("sheet.create")]
    public async Task ReadOnlyWorkbook_RejectsWritesAndRetainsSavedContents(string command)
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var path = Path.Join(directory, "read-only-writes.xlsx");
            var sessionId = await CreateSessionAsync(service, path);
            sessions[sessionId] = 0;
            await WriteMarkerAsync(service, sessionId, "Saved baseline");
            await CloseSessionAsync(service, sessionId, save: true);
            sessions.TryRemove(sessionId, out _);
            sessionId = await OpenSessionAsync(service, path);
            sessions[sessionId] = 0;
            var batch = Assert.IsAssignableFrom<IExcelBatch>(
                service.SessionManager.GetSession(sessionId));
            batch.Execute((context, _) =>
                context.Book.ChangeFileAccess(Excel.XlFileAccess.xlReadOnly, Type.Missing, false));
            Assert.True(batch.Execute((context, _) => context.Book.ReadOnly));
            Assert.True(batch.Execute((context, _) => context.Book.Saved));
            var beforeSheets = await service.ProcessAsync(new ServiceRequest
            {
                Command = "sheet.list",
                SessionId = sessionId
            });
            RequireSuccess(beforeSheets);
            var response = await service.ProcessAsync(new ServiceRequest
            {
                Command = command,
                SessionId = sessionId,
                Args = command == "sheet.create"
                    ? """{"sheetName":"RejectedSheet"}"""
                    : """{"sheetName":"Sheet1","rangeAddress":"A1","overwritePolicy":"allow","values":[["Rejected marker"]]}"""
            });

            Assert.False(response.Success);
            Assert.Contains("read-only", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
            Assert.Same(batch, service.SessionManager.GetSession(sessionId));
            Assert.True(batch.Execute((context, _) => context.Book.Saved));
            Assert.Equal("Saved baseline", await ReadMarkerAsync(service, sessionId));
            var afterSheets = await service.ProcessAsync(new ServiceRequest
            {
                Command = "sheet.list",
                SessionId = sessionId
            });
            RequireSuccess(afterSheets);
            Assert.Equal(beforeSheets.Result, afterSheets.Result);

            var save = await service.ProcessAsync(new ServiceRequest
            {
                Command = "session.close",
                SessionId = sessionId,
                Args = """{"save":true}"""
            });
            Assert.False(save.Success);
            Assert.Contains("read-only", save.ErrorMessage, StringComparison.OrdinalIgnoreCase);
            Assert.Same(batch, service.SessionManager.GetSession(sessionId));
            await CloseSessionAsync(service, sessionId, save: false);
            sessions.TryRemove(sessionId, out _);
            var reopened = await OpenSessionAsync(service, path);
            sessions[reopened] = 0;
            Assert.Equal("Saved baseline", await ReadMarkerAsync(service, reopened));
        });
    }

    [Theory]
    [InlineData("session.close")]
    [InlineData("workbook.save-as")]
    public async Task CancelledSave_ReturnsFailureAndRetainsUnsavedSession(string command)
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var path = Path.Join(directory, "cancelled-save.xlsx");
            var targetPath = Path.Join(directory, "cancelled-save-as.xlsx");
            var sessionId = await CreateSessionAsync(service, path);
            sessions[sessionId] = 0;
            PrepareSaveMarkerWorkbook(Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(sessionId)));
            await WriteMarkerAsync(service, sessionId, "Saved baseline");
            await CloseSessionAsync(service, sessionId, save: true);
            sessions.TryRemove(sessionId, out _);
            sessionId = await OpenSessionAsync(service, path);
            sessions[sessionId] = 0;
            await WriteMarkerAsync(service, sessionId, "Unsaved marker");
            var batch = Assert.IsAssignableFrom<IExcelBatch>(
                service.SessionManager.GetSession(sessionId));
            Assert.False(batch.Execute((context, _) => context.Book.ReadOnly));
            Assert.False(batch.Execute((context, _) => context.Book.Saved));
            var eventCount = 0;
            Excel.AppEvents_WorkbookBeforeSaveEventHandler cancelSave =
                (Excel.Workbook _, bool _, ref bool cancel) =>
                {
                    eventCount++;
                    cancel = true;
                };
            batch.Execute((context, _) => context.App.WorkbookBeforeSave += cancelSave);
            try
            {
                var response = await service.ProcessAsync(new ServiceRequest
                {
                    Command = command,
                    SessionId = sessionId,
                    Args = command == "session.close"
                        ? """{"save":true}"""
                        : JsonSerializer.Serialize(new { targetPath }, ServiceProtocol.JsonOptions)
                });

                Assert.True(eventCount > 0, "Excel did not reach its before-save event.");
                Assert.False(response.Success);
                Assert.Contains("not saved", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
                Assert.Contains("remain", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
                Assert.Same(batch, service.SessionManager.GetSession(sessionId));
                Assert.False(batch.Execute((context, _) => context.Book.Saved));
                Assert.Equal(path, batch.Execute((context, _) => context.Book.FullName), ignoreCase: true);
                Assert.Equal(path, batch.WorkbookPath, ignoreCase: true);
                Assert.Equal("Unsaved marker", await ReadMarkerAsync(service, sessionId));
                Assert.False(File.Exists(targetPath));
                using var state = JsonDocument.Parse(Assert.IsType<string>(response.PartialState));
                var save = state.RootElement.GetProperty("save");
                Assert.True(save.GetProperty("hasUnsavedChanges").GetBoolean());
                Assert.True(save.GetProperty("excelReportedSaveSucceeded").ValueKind is JsonValueKind.Null or JsonValueKind.False);
            }
            finally
            {
                if (service.SessionManager.GetSession(sessionId) is not null)
                {
                    batch.Execute((context, _) => context.App.WorkbookBeforeSave -= cancelSave);
                }
            }

            await CloseSessionAsync(service, sessionId, save: false);
            sessions.TryRemove(sessionId, out _);
            var reopened = await OpenSessionAsync(service, path);
            sessions[reopened] = 0;
            Assert.Equal("Saved baseline", await ReadMarkerAsync(service, reopened));
        });
    }

    [Fact]
    public async Task Controller_TrayExitKeepsSavedWorkbookOpenedAfterSelection()
    {
        await RunWithCleanupAsync(async (_, directory, _, processes) =>
        {
            await RunWithWorkerControllerAsync(processes, async (controller, observed) =>
            {
                var emptyMenu = controller.Sessions;
                Assert.Empty(emptyMenu);
                var filePath = Path.Join(directory, "opened-after-click.xlsx");
                var id = GetSessionId(await controller.ProcessAsync(new ServiceRequest
                {
                    Command = "session.create",
                    Args = JsonSerializer.Serialize(new { filePath })
                }));
                using var observer = ExcelNativeProcessObserver.Capture(Assert.Single(observed()));
                var status = new ServiceRequest { Command = "workbook.get-info", SessionId = id };
                var info = await controller.ProcessAsync(status);
                RequireSuccess(info);
                using var data = JsonDocument.Parse(info.Result!);
                Assert.True(data.RootElement.GetProperty("saved").GetBoolean());

                await Assert.ThrowsAsync<InvalidOperationException>(() => controller.ShutdownFromTrayAsync(emptyMenu));
                Assert.Equal(ExcelNativeProcessState.Alive, observer.Observe().State);
                RequireSuccess(await controller.ProcessAsync(status));
                var current = Assert.Single(controller.Sessions);
                Assert.Equal(id, current.SessionId);
                Assert.Null(await controller.ShutdownFromTrayAsync([current]));
                Assert.Empty(controller.Sessions);
                var exit = observer.Observe();
                Assert.Equal(ExcelNativeProcessState.Exited, exit.State);
                Assert.Equal(0u, exit.ExitCode);
            });
        });
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(false, false)]
    [InlineData(false, true)]
    public async Task Controller_TrayCloseRequiresTheWorkbookThatWasShown(bool save, bool reopen)
    {
        await RunWithCleanupAsync(async (service, directory, sessions, processes) =>
        {
            var original = Path.Join(directory, reopen ? "example.xlsm" : "R&D.xlsx");
            var targetPath = reopen ? original
                : Path.Join(Directory.CreateDirectory(Path.Join(directory, "Other folder")).FullName, "R&D.xlsx");
            if (reopen)
            {
                var author = await CreateSessionAsync(service, original);
                sessions[author] = 0;
                var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(author));
                PrepareSaveMarkerWorkbook(batch);
                const string events = """
                    Private Sub Workbook_Open()
                        Me.Worksheets(1).Range("A1").Value2 = "new edits"
                    End Sub
                    """;
                batch.Execute((context, _) => PersistentServiceVbaFixture.AddEventCode(context.Book, events));
                await CloseSessionAsync(service, author, save: true);
                sessions.TryRemove(author, out _);
            }

            await RunWithWorkerControllerAsync(processes, async (controller, observed) =>
            {
                var id = GetSessionId(await controller.ProcessAsync(new ServiceRequest
                {
                    Command = reopen ? "session.open" : "session.create",
                    Args = JsonSerializer.Serialize(new { filePath = original })
                }));
                var selection = Assert.Single(controller.Sessions);
                Assert.Equal(original, selection.FilePath, ignoreCase: true);
                if (reopen)
                {
                    var enabled = await controller.ProcessAsync(new ServiceRequest
                    {
                        Command = "session.enable-macros",
                        SessionId = id,
                        Args = """{"approved":true,"allowReopen":true}"""
                    });
                    RequireSuccess(enabled);
                    using var data = JsonDocument.Parse(enabled.Result!);
                    Assert.True(data.RootElement.GetProperty("security").GetProperty("reopened").GetBoolean());
                }
                else
                {
                    RequireSuccess(await controller.ProcessAsync(new ServiceRequest
                    {
                        Command = "workbook.save-as",
                        SessionId = id,
                        Args = JsonSerializer.Serialize(new { targetPath })
                    }));
                    RequireSuccess(await controller.ProcessAsync(new ServiceRequest
                    {
                        Command = "range.set-values",
                        SessionId = id,
                        Args = """{"sheetName":"Sheet1","rangeAddress":"A1","overwritePolicy":"allow","values":[["new edits"]]}"""
                    }));
                }

                var visible = await controller.ProcessAsync(new ServiceRequest
                {
                    Command = "range.get-values",
                    SessionId = id,
                    Args = """{"sheetName":"Sheet1","rangeAddress":"A1"}"""
                });
                RequireSuccess(visible);
                Assert.Contains("new edits", visible.Result, StringComparison.Ordinal);

                var baseline = await HashPhysicalWorkbookAsync(targetPath);
                var stale = await controller.ProcessAsync(ServiceRequest.CloseFromTray(selection, save));
                Assert.False(stale.Success, "An old choice closed the replacement workbook.");
                Assert.Equal(baseline, await HashPhysicalWorkbookAsync(targetPath));
                Assert.Contains("changed", stale.ErrorMessage, StringComparison.OrdinalIgnoreCase);
                var current = Assert.Single(controller.Sessions);
                Assert.Equal(id, current.SessionId);
                Assert.NotEqual(selection.LocationRevision, current.LocationRevision);
                Assert.Equal(targetPath, current.FilePath, ignoreCase: true);
                using var observer = ExcelNativeProcessObserver.Capture(Assert.Single(observed()));
                RequireSuccess(await controller.ProcessAsync(ServiceRequest.CloseFromTray(current, save: true)));
                Assert.Empty(controller.Sessions);
                var exit = observer.Observe();
                Assert.Equal(ExcelNativeProcessState.Exited, exit.State);
                Assert.Equal(0u, exit.ExitCode);
            });
            var reopened = await OpenSessionAsync(service, targetPath);
            sessions[reopened] = 0;
            Assert.Equal("new edits", await ReadMarkerAsync(service, reopened));
        });
    }

    [Theory]
    [InlineData("workbook.save-as", false)]
    [InlineData("workbook.save-as", true)]
    [InlineData("session.save", true)]
    public async Task Controller_CleanWorkbookVeto_AllowsVerifiedRetryToSameDestination(string command, bool samePath)
    {
        await RunWithCleanupAsync(async (service, directory, sessions, processes) =>
        {
            var source = Path.Join(directory, "clean.xlsm");
            var targetPath = samePath ? source : Path.Join(directory, "retry.xlsm");
            var saveArguments = command == "session.save" ? null : new { targetPath, overwrite = samePath };
            var author = await CreateSessionAsync(service, source);
            sessions[author] = 0;
            var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(author));
            PrepareSaveMarkerWorkbook(batch);
            await WriteMarkerAsync(service, author, "Saved baseline");
            // Arm only on a fresh open. Cancelling must not dirty the fixture or veto authoring.
            const string events = """
                Private vetoNext As Boolean
                Private markRetry As Boolean
                Private Sub Workbook_Open()
                    vetoNext = True
                End Sub
                Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
                    If vetoNext Then
                        Cancel = True
                        vetoNext = False
                        markRetry = True
                    ElseIf markRetry Then
                        Me.Worksheets(1).Range("B1").Value2 = "Verified retry"
                        markRetry = False
                    End If
                End Sub
                """;
            batch.Execute((context, _) => PersistentServiceVbaFixture.AddEventCode(context.Book, events));
            await CloseSessionAsync(service, author, save: true);
            sessions.TryRemove(author, out _);
            var baseline = await HashPhysicalWorkbookAsync(source);

            await RunWithWorkerControllerAsync(processes, async (controller, observedProcesses) =>
            {
                var session = GetSessionId(await controller.ProcessAsync(new ServiceRequest
                {
                    Command = "session.open",
                    Args = JsonSerializer.Serialize(new { filePath = source })
                }));
                Task<ServiceResponse> SendAsync(string command, object? args = null) =>
                    controller.ProcessAsync(new ServiceRequest
                    {
                        Command = command,
                        SessionId = session,
                        Args = args is null ? null : JsonSerializer.Serialize(args)
                    });
                async Task CheckCleanAsync(string path)
                {
                    var info = await SendAsync("workbook.get-info");
                    RequireSuccess(info);
                    using var data = JsonDocument.Parse(info.Result!);
                    Assert.True(data.RootElement.GetProperty("saved").GetBoolean());
                    Assert.Equal(path, data.RootElement.GetProperty("fullName").GetString(), ignoreCase: true);
                    Assert.Equal(path, Assert.Single(controller.Sessions).FilePath, ignoreCase: true);
                }

                var enabled = await SendAsync("session.enable-macros", new { approved = true, allowReopen = true });
                RequireSuccess(enabled);
                using var enabledData = JsonDocument.Parse(enabled.Result!);
                Assert.True(enabledData.RootElement.GetProperty("security").GetProperty("reopened").GetBoolean());
                var process = enabledData.RootElement.GetProperty("excelProcess");
                Assert.Equal("confirmed", process.GetProperty("status").GetString());
                var identity = Assert.Single(observedProcesses());
                var started = identity.StartedAtUtcFileTime.ToString(System.Globalization.CultureInfo.InvariantCulture);
                Assert.Equal(identity.ProcessId, process.GetProperty("processId").GetInt32());
                Assert.Equal(started, process.GetProperty("startedAtUtcFileTime").GetString());
                using var observer = ExcelNativeProcessObserver.Capture(identity);
                Assert.Equal(ExcelNativeProcessState.Alive, observer.Observe().State);

                await CheckCleanAsync(source);
                var cancelled = await SendAsync(command, saveArguments);
                await CheckCleanAsync(source);
                if (!samePath)
                    Assert.False(File.Exists(targetPath));
                Assert.Equal(baseline, await HashPhysicalWorkbookAsync(source));
                Assert.False(cancelled.Success, $"Workbook_BeforeSave vetoed {command} on a clean workbook.");
                using var state = JsonDocument.Parse(Assert.IsType<string>(cancelled.PartialState));
                Assert.Equal("unknown", state.RootElement.GetProperty("outcome").GetString());
                if (command == "session.save")
                {
                    var evidence = state.RootElement.GetProperty("save");
                    Assert.False(evidence.GetProperty("hasUnsavedChanges").GetBoolean());
                    Assert.True(evidence.GetProperty("excelReportedSaveSucceeded").ValueKind is JsonValueKind.Null or JsonValueKind.False);
                }

                RequireSuccess(await SendAsync(command, saveArguments));
                await CheckCleanAsync(targetPath);
                var closed = await SendAsync("session.close", new { save = false });
                RequireSuccess(closed);
                Assert.Null(closed.ReadCommandResult("session.close", requestSessionId: session).Warnings);
                Assert.Empty(controller.Sessions);
                var exit = observer.Observe();
                Assert.Equal(ExcelNativeProcessState.Exited, exit.State);
                Assert.Equal(0u, exit.ExitCode);

                var list = await controller.ProcessAsync(new ServiceRequest { Command = "session.list" });
                RequireSuccess(list);
                using var history = JsonDocument.Parse(list.Result!);
                var receipt = Assert.Single(history.RootElement.GetProperty("recentCloseAttempts").EnumerateArray());
                Assert.Equal(session, receipt.GetProperty("sessionId").GetString());
                Assert.True(receipt.GetProperty("closeConfirmed").GetBoolean());
                Assert.True(receipt.GetProperty("sessionReleased").GetBoolean());
                Assert.False(receipt.GetProperty("saveConfirmed").GetBoolean());
                var native = receipt.GetProperty("nativeExit");
                Assert.Equal(identity.ProcessId, native.GetProperty("processId").GetInt32());
                Assert.Equal(started, native.GetProperty("startedAtUtcFileTime").GetString());
                Assert.Equal("Exited", native.GetProperty("state").GetString());
                Assert.Equal(0u, native.GetProperty("exitCode").GetUInt32());
            });

            if (!samePath)
                Assert.Equal(baseline, await HashPhysicalWorkbookAsync(source));
            var reopened = await OpenSessionAsync(service, targetPath);
            sessions[reopened] = 0;
            Assert.Equal("Saved baseline", await ReadMarkerAsync(service, reopened));
            Assert.Equal("Verified retry", await ReadMarkerAsync(service, reopened, rangeAddress: "B1"));
        });
    }

    [Fact]
    public async Task SaveAs_AfterSaveEdits_ReturnsFailureAndTracksNewPath()
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            const string baselineMarker = "Saved baseline";
            const string requestedMarker = "Requested Save As edit";
            const string lateMarker = "Edited by AfterSave";
            var path = Path.Join(directory, "before-save-as.xlsx");
            var targetPath = Path.Join(directory, "after-save-as.xlsx");
            var sessionId = await CreateSessionAsync(service, path);
            sessions[sessionId] = 0;
            PrepareSaveMarkerWorkbook(Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(sessionId)));
            await WriteMarkerAsync(service, sessionId, baselineMarker);
            await CloseSessionAsync(service, sessionId, save: true);
            sessions.TryRemove(sessionId, out _);
            sessionId = await OpenSessionAsync(service, path);
            sessions[sessionId] = 0;
            await WriteMarkerAsync(service, sessionId, requestedMarker);
            var batch = Assert.IsAssignableFrom<IExcelBatch>(
                service.SessionManager.GetSession(sessionId));
            var eventCount = 0;
            Excel.AppEvents_WorkbookAfterSaveEventHandler dirtyAfterSave =
                (Excel.Workbook workbook, bool success) =>
                {
                    if (!success || !string.Equals(workbook.FullName, targetPath, StringComparison.OrdinalIgnoreCase))
                        return;
                    eventCount++;
                    WriteLateCloseSaveMarker(workbook, lateMarker);
                };
            ServiceResponse response;
            batch.Execute((context, _) => context.App.WorkbookAfterSave += dirtyAfterSave);
            try
            {
                response = await service.ProcessAsync(new ServiceRequest
                {
                    Command = "workbook.save-as",
                    SessionId = sessionId,
                    Args = JsonSerializer.Serialize(new { targetPath }, ServiceProtocol.JsonOptions)
                });

                Assert.Equal(1, eventCount);
                Assert.False(response.Success);
                Assert.Same(batch, service.SessionManager.GetSession(sessionId));
                Assert.False(batch.Execute((context, _) => context.Book.Saved));
                Assert.Equal(lateMarker, await ReadMarkerAsync(service, sessionId));
                Assert.Equal(targetPath, batch.Execute((context, _) => context.Book.FullName), ignoreCase: true);
                Assert.Equal(targetPath, batch.WorkbookPath, ignoreCase: true);
                Assert.True(service.SessionManager.TryGetFilePath(sessionId, out var trackedPath));
                Assert.Equal(targetPath, trackedPath, ignoreCase: true);
                var duplicate = await service.ProcessAsync(new ServiceRequest
                {
                    Command = "session.open",
                    Args = JsonSerializer.Serialize(new { filePath = targetPath }, ServiceProtocol.JsonOptions)
                });
                Assert.False(duplicate.Success);
                Assert.Contains("already open", duplicate.ErrorMessage, StringComparison.OrdinalIgnoreCase);
            }
            finally
            {
                batch.Execute((context, _) => context.App.WorkbookAfterSave -= dirtyAfterSave);
            }

            await CloseSessionAsync(service, sessionId, save: false);
            sessions.TryRemove(sessionId, out _);
            foreach (var (savedPath, marker) in new[] { (path, baselineMarker), (targetPath, requestedMarker) })
            {
                var reopened = await OpenSessionAsync(service, savedPath);
                sessions[reopened] = 0;
                Assert.Equal(marker, await ReadMarkerAsync(service, reopened));
                await CloseSessionAsync(service, reopened, save: false);
                sessions.TryRemove(reopened, out _);
            }

            Assert.DoesNotContain("was not saved", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("unsaved changes", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
            using var state = JsonDocument.Parse(Assert.IsType<string>(response.PartialState));
            var save = state.RootElement.GetProperty("save");
            Assert.True(save.GetProperty("hasUnsavedChanges").GetBoolean());
            Assert.True(save.GetProperty("excelReportedSaveSucceeded").GetBoolean());
            Assert.False(save.TryGetProperty("observationError", out _));
            Assert.False(state.RootElement.TryGetProperty("initialSaveConfirmed", out _));
        });
    }

    [Fact]
    public async Task SaveCopyAs_AfterNativeFormatChange_UsesLiveWorkbookBeforeRediscovery()
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var source = Path.Join(directory, "original.xlsx");
            var converted = Path.Join(directory, "converted.xlsm");
            var copy = Path.Join(directory, "copy.xlsm");
            var wrongFormat = Path.Join(directory, "wrong-format.xlsx");
            var session = await CreateSessionAsync(service, source);
            sessions[session] = 0;
            var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(session));
            PrepareSaveMarkerWorkbook(batch);
            await WriteMarkerAsync(service, session, "original");
            RequireSuccess(await service.ProcessAsync(new ServiceRequest { Command = "session.save", SessionId = session }));
            var originalHash = await HashPhysicalWorkbookAsync(source);

            // Excel or a macro can change the live format before the next discovery.
            await WriteMarkerAsync(service, session, "converted");
            batch.Execute((context, _) => context.Book.SaveAs(converted, Excel.XlFileFormat.xlOpenXMLWorkbookMacroEnabled));
            Assert.Equal(converted, batch.Execute((context, _) => context.Book.FullName), ignoreCase: true);
            Assert.Equal(Excel.XlFileFormat.xlOpenXMLWorkbookMacroEnabled, batch.Execute((context, _) => context.Book.FileFormat));
            var convertedHash = await HashPhysicalWorkbookAsync(converted);
            await WriteMarkerAsync(service, session, "copy only");

            var accepted = await SaveCheckedCopyAsync(service, session, copy);
            RequireSuccess(accepted);
            using var receipt = JsonDocument.Parse(accepted.Result!);
            Assert.Equal(copy, receipt.RootElement.GetProperty("filePath").GetString(), ignoreCase: true);
            var rejected = await SaveCheckedCopyAsync(service, session, wrongFormat);
            Assert.False(rejected.Success);
            Assert.Equal("InvalidInput", rejected.ErrorCategory);
            Assert.Contains(".xlsm", rejected.ErrorMessage, StringComparison.OrdinalIgnoreCase);
            Assert.False(File.Exists(wrongFormat));
            var activeTarget = await SaveCheckedCopyAsync(service, session, converted,
                new { baselinePath = copy, allowedParts = Array.Empty<string>() }, overwrite: true);
            Assert.False(activeTarget.Success);
            Assert.Equal("InvalidInput", activeTarget.ErrorCategory);
            Assert.Contains("active workbook", activeTarget.ErrorMessage, StringComparison.OrdinalIgnoreCase);
            Assert.Empty(Directory.GetFiles(directory, ".excelmcp.*.tmp.*"));
            Assert.Equal(converted, batch.Execute((context, _) => context.Book.FullName), ignoreCase: true);
            Assert.False(batch.Execute((context, _) => context.Book.Saved));
            Assert.Equal("copy only", await ReadMarkerAsync(service, session));
            await CloseSessionAsync(service, session, save: false);
            sessions.TryRemove(session, out _);

            Assert.Equal(originalHash, await HashPhysicalWorkbookAsync(source));
            Assert.Equal(convertedHash, await HashPhysicalWorkbookAsync(converted));
            var reopened = await OpenSessionAsync(service, copy);
            sessions[reopened] = 0;
            var copied = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(reopened));
            Assert.Equal(Excel.XlFileFormat.xlOpenXMLWorkbookMacroEnabled, copied.Execute((context, _) => context.Book.FileFormat));
            Assert.Equal("copy only", await ReadMarkerAsync(service, reopened));
        });
    }

    [Fact]
    public async Task CloseWithoutSaving_DiscardsEditsAndPreservesOtherWorkbook()
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var path = Path.Join(directory, "discard.xlsx");
            var sessionId = await CreateSessionAsync(service, path);
            sessions[sessionId] = 0;
            await WriteMarkerAsync(service, sessionId, "Saved");
            Assert.Equal("Saved", await ReadMarkerAsync(service, sessionId));
            await CloseSessionAsync(service, sessionId, save: true);
            sessions.TryRemove(sessionId, out _);
            sessionId = await OpenSessionAsync(service, path);
            sessions[sessionId] = 0;
            Assert.Equal("Saved", await ReadMarkerAsync(service, sessionId));
            var neighbor = await CreateSessionAsync(service, Path.Join(directory, "neighbor.xlsx"));
            sessions[neighbor] = 0;
            await WriteMarkerAsync(service, neighbor, "Retained neighbor");

            await WriteMarkerAsync(service, sessionId, "Discarded");
            Assert.Equal("Discarded", await ReadMarkerAsync(service, sessionId));
            await CloseSessionAsync(service, sessionId, save: false);
            sessions.TryRemove(sessionId, out _);
            await AssertSessionIdsAsync(service, neighbor);
            Assert.Equal("Retained neighbor", await ReadMarkerAsync(service, neighbor));

            var reopened = await OpenSessionAsync(service, path);
            sessions[reopened] = 0;
            Assert.NotEqual(sessionId, reopened);
            Assert.Equal("Saved", await ReadMarkerAsync(service, reopened));
            Assert.Equal("Retained neighbor", await ReadMarkerAsync(service, neighbor));
        });
    }

    [Fact]
    public async Task CloseMissingSession_PreservesLiveWorkbookAndAllowsRecovery()
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var sessionId = await CreateSessionAsync(service, Path.Join(directory, "retained.xlsx"));
            sessions[sessionId] = 0;
            await WriteMarkerAsync(service, sessionId, "Retained");
            Assert.Equal("Retained", await ReadMarkerAsync(service, sessionId));
            var batch = service.SessionManager.GetSession(sessionId);
            var missing = $"missing-{Guid.NewGuid():N}";
            var rejected = await service.ProcessAsync(new ServiceRequest
            {
                Command = "session.close",
                SessionId = missing,
                Args = """{"save":true}"""
            });
            Assert.False(rejected.Success);
            Assert.Equal("SessionNotFound", rejected.ErrorCategory);
            Assert.Equal(missing, rejected.SessionId);
            Assert.Contains("not found", rejected.ErrorMessage, StringComparison.OrdinalIgnoreCase);
            await AssertSessionIdsAsync(service, sessionId);
            Assert.Same(batch, service.SessionManager.GetSession(sessionId));
            Assert.Equal("Retained", await ReadMarkerAsync(service, sessionId));
            await WriteMarkerAsync(service, sessionId, "Recovered");
            Assert.Equal("Recovered", await ReadMarkerAsync(service, sessionId));
            await CloseSessionAsync(service, sessionId, save: true);
            sessions.TryRemove(sessionId, out _);
            await AssertSessionIdsAsync(service);
        });
    }

    [Fact]
    public async Task ConcurrentWorkbookWorkflows_StayIsolatedAndPersist()
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            const int workflowCount = 4;
            var openedCount = 0;
            var allOpened = new TaskCompletionSource<bool>(
                TaskCreationOptions.RunContinuationsAsynchronously);
            var releaseWorkflows = new TaskCompletionSource<bool>(
                TaskCreationOptions.RunContinuationsAsynchronously);
            var startupFailure = new TaskCompletionSource<Exception>(
                TaskCreationOptions.RunContinuationsAsynchronously);
            var workflows = Enumerable.Range(0, workflowCount).Select(index => Task.Run(async () =>
            {
                var workbookPath = Path.Join(directory, $"concurrent-{index}.xlsx");
                var sheetName = $"Data{index}";
                var marker = $"Marker-{index}";
                try
                {
                    var sessionId = await CreateSessionAsync(service, workbookPath);
                    sessions[sessionId] = 0;
                    if (Interlocked.Increment(ref openedCount) == workflowCount)
                    {
                        allOpened.TrySetResult(true);
                    }

                    await releaseWorkflows.Task;
                    await CreateSheetAsync(service, sessionId, sheetName);
                    await WriteWorkflowValuesAsync(service, sessionId, sheetName, marker, index);
                    Assert.Equal(marker, await ReadMarkerAsync(service, sessionId, sheetName));
                    await FormatWorkflowValuesAsync(service, sessionId, sheetName);
                    var saveState = CaptureSaveState(service, sessionId, workbookPath);
                    Assert.True(saveState.FileExists);
                    Assert.True(saveState.FileLength > 0);
                    Assert.False(saveState.ReadOnly);
                    Assert.False(saveState.HasReadOnlyAttribute);
                    Assert.False(saveState.Saved);
                    Assert.True(saveState.ProcessAlive);
                    Assert.True(saveState.Identity.StartedAtUtcFileTime > 0);
                    Assert.Equal(
                        Path.GetFullPath(workbookPath),
                        saveState.ExcelFullName,
                        ignoreCase: true);
                    var closed = await CloseSessionAsync(service, sessionId, save: true, saveState: saveState);
                    using (var receipt = JsonDocument.Parse(closed.Result!))
                        Assert.True(receipt.RootElement.GetProperty("saved").GetBoolean());
                    sessions.TryRemove(sessionId, out _);

                    Assert.True(File.Exists(workbookPath), $"Expected workbook to exist: {workbookPath}");
                    var reopenedSessionId = await OpenSessionAsync(service, workbookPath);
                    sessions[reopenedSessionId] = 0;
                    Assert.NotEqual(sessionId, reopenedSessionId);
                    var persisted = await ReadMarkerAsync(service, reopenedSessionId, sheetName);
                    Assert.Equal($"File-{index}", await ReadMarkerAsync(service, reopenedSessionId, sheetName, "A2"));
                    var format = await service.ProcessAsync(new ServiceRequest
                    {
                        Command = "rangeformat.get-format",
                        SessionId = reopenedSessionId,
                        Args = JsonSerializer.Serialize(new { sheetName, rangeAddress = "A1:A2" }, ServiceProtocol.JsonOptions)
                    });
                    RequireSuccess(format);
                    using (var snapshot = JsonDocument.Parse(format.Result!))
                    {
                        var cells = snapshot.RootElement.GetProperty("cells");
                        Assert.Equal(2, cells.GetArrayLength());
                        Assert.All(cells.EnumerateArray(), cell =>
                            Assert.True(cell.GetProperty("stored").GetProperty("font").GetProperty("bold").GetBoolean()));
                    }
                    await CloseSessionAsync(service, reopenedSessionId, save: false);
                    sessions.TryRemove(reopenedSessionId, out _);
                    return new WorkflowResult(
                        index,
                        workbookPath,
                        persisted,
                        saveState.Identity.ProcessId);
                }
                catch (Exception ex)
                {
                    startupFailure.TrySetResult(ex);
                    throw;
                }
            })).ToArray();

            Exception? workflowFailure = null;
            WorkflowResult[]? results = null;
            try
            {
                var readiness = await Task.WhenAny(allOpened.Task, startupFailure.Task)
                    .WaitAsync(TimeSpan.FromMinutes(2));
                if (readiness == startupFailure.Task)
                {
                    throw await startupFailure.Task;
                }

                Assert.Equal(workflowCount, service.SessionCount);
                var list = await service.ProcessAsync(new ServiceRequest { Command = "session.list" });
                RequireSuccess(list);
                using (var result = JsonDocument.Parse(list.Result!))
                {
                    var openSessionIds = result.RootElement
                        .GetProperty("sessions")
                        .EnumerateArray()
                        .Select(item => item.GetProperty("sessionId").GetString())
                        .ToArray();
                    Assert.Equal(workflowCount, openSessionIds.Length);
                    Assert.All(sessions.Keys, sessionId => Assert.Contains(sessionId, openSessionIds));
                }
            }
            catch (Exception ex)
            {
                workflowFailure = ex;
            }
            finally
            {
                releaseWorkflows.TrySetResult(true);
                var completed = Task.WhenAll(workflows);
                try
                {
                    results = await completed;
                }
                catch (Exception ex)
                {
                    // Await throws only one failure. Include all peers and count a startup failure once.
                    IEnumerable<Exception> failures = completed.Exception?.InnerExceptions ?? [ex];
                    if (workflowFailure is not null)
                        failures = failures.Prepend(workflowFailure);
                    workflowFailure = new AggregateException("Concurrent workbook workflows failed.", failures.Distinct());
                }
            }

            if (workflowFailure is not null)
            {
                throw workflowFailure;
            }

            Assert.NotNull(results);
            Assert.Equal(workflowCount, results.Length);
            Assert.Equal(
                workflowCount,
                results.Select(result => result.FilePath).Distinct(StringComparer.OrdinalIgnoreCase).Count());
            Assert.Equal(
                workflowCount,
                results.Select(result => result.ExcelProcessId).Distinct().Count());
            Assert.All(
                results,
                result => Assert.Equal($"Marker-{result.Index}", result.PersistedValue));

            Assert.Equal(0, service.SessionCount);
            var finalList = await service.ProcessAsync(new ServiceRequest { Command = "session.list" });
            RequireSuccess(finalList);
            using var finalResult = JsonDocument.Parse(finalList.Result!);
            Assert.Empty(finalResult.RootElement.GetProperty("sessions").EnumerateArray());
        });
    }

    // Status reads wait only briefly for Excel, so a freshly started Excel can
    // report "unknown" at first. Poll like an agent would until it settles.
    internal static async Task<string> WaitForSettledSessionListAsync(
        ExcelMcpService service,
        string sessionId)
    {
        var deadline = DateTime.UtcNow + TimeSpan.FromSeconds(10);
        while (true)
        {
            var list = await service.ProcessAsync(new ServiceRequest { Command = "session.list" });
            RequireSuccess(list);
            using (var document = JsonDocument.Parse(list.Result!))
            {
                var state = document.RootElement.GetProperty("sessions").EnumerateArray()
                    .Where(item => item.GetProperty("sessionId").GetString() == sessionId)
                    .Select(item => item.GetProperty("excelState").GetString())
                    .FirstOrDefault();
                if (state != "unknown" || DateTime.UtcNow >= deadline)
                    return list.Result!;
            }

            await Task.Delay(TimeSpan.FromMilliseconds(100));
        }
    }

    private static async Task RunWithWorkerControllerAsync(
        TestExcelProcessScope processes,
        Func<ExcelController, Func<ExcelProcessIdentity[]>, Task> test,
        Func<ExcelWorkerClient, Task>? initializeWorker = null)
    {
        var executable = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,
            @"..\..\..\..\..\src\ExcelMcp.CLI\bin\Release\net10.0-windows\excelcli.exe"));
        var controller = new ExcelController(launcher: new(executable, []), initializeWorker: initializeWorker);
        var observed = new ConcurrentDictionary<ExcelProcessIdentity, byte>();
        controller.ExcelProcessObserved += identity =>
        {
            if (observed.TryAdd(identity, 0))
                processes.RecordWorkerProcess(identity);
        };
        ExcelProcessIdentity[] ObservedProcesses() => observed.Keys.ToArray();

        var failure = await Record.ExceptionAsync(() => test(controller, ObservedProcesses));
        void Collect(Exception? error)
        {
            if (error is not null)
                failure = PersistentServiceCleanupFailures.Combine(failure, error);
        }

        // This private controller only opens workbooks created by the current test.
        foreach (var session in controller.Sessions)
        {
            Collect(await Record.ExceptionAsync(async () =>
            {
                var response = await controller.ProcessAsync(new ServiceRequest
                {
                    Command = "session.close",
                    SessionId = session.SessionId,
                    Args = "{\"save\":false}"
                });
                RequireSuccess(response);
            }));
        }
        Collect(await Record.ExceptionAsync(async () => Assert.Null(await controller.RequestShutdownAsync())));
        Collect(Record.Exception(controller.Dispose));
        PersistentServiceCleanupFailures.ThrowIfFailed(failure);
    }

    private static Task RunWithCleanupAsync(
        Func<ExcelMcpService, string, ConcurrentDictionary<string, byte>, Task> test) =>
        RunWithCleanupAsync((service, directory, sessions, _) => test(service, directory, sessions));

    private static async Task RunWithCleanupAsync(
        Func<ExcelMcpService, string, ConcurrentDictionary<string, byte>, TestExcelProcessScope, Task> test)
    {
        var directory = Path.Join(
            Path.GetTempPath(),
            $"ServiceWorkbookLifecycleTests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(directory);
        var sessions = new ConcurrentDictionary<string, byte>();
        using var excelProcesses = new TestExcelProcessScope(isolateDiscovery: true);
        var service = new ExcelMcpService();
        Exception? failure = null;

        try
        {
            await test(service, directory, sessions, excelProcesses);
        }
        catch (Exception ex)
        {
            failure = ex;
        }
        finally
        {
            var remaining = service.SessionManager.ActiveSessionIds.ToHashSet(StringComparer.Ordinal);
            foreach (var sessionId in sessions.Keys.Where(remaining.Contains))
            {
                try
                {
                    // Directly, because a service that has shut down accepts no requests.
                    service.SessionManager.CloseSession(sessionId, save: false);
                }
                catch (Exception ex)
                {
                    failure = PersistentServiceCleanupFailures.Combine(failure, ex);
                }
            }

            try
            {
                service.Dispose();
                // A stopped service leaves what it could not close; release that here.
                service.SessionManager.Dispose();
            }
            catch (Exception ex)
            {
                failure = PersistentServiceCleanupFailures.Combine(failure, ex);
            }

            failure = CheckFixtureCleanup(excelProcesses, directory, failure);
        }

        PersistentServiceCleanupFailures.ThrowIfFailed(failure);
    }

    private static Exception? CheckFixtureCleanup(
        TestExcelProcessScope processes, string directory, Exception? failure, Exception? cleanup = null)
    {
        if (cleanup is not null)
            failure = PersistentServiceCleanupFailures.Combine(failure, cleanup);
        var leftover = processes.FindLeftovers();
        if (leftover is not null)
            failure = PersistentServiceCleanupFailures.Combine(failure, leftover);

        // Retain the fixture for unresolved workers or Excel instances. A
        // confirmed nonzero exit alone need not prevent directory cleanup.
        if (cleanup is null && (leftover is null || processes.AllExited) &&
            Record.Exception(() => Directory.Delete(directory, recursive: true)) is { } deletion)
        {
            failure = PersistentServiceCleanupFailures.Combine(failure, deletion);
        }

        return failure;
    }

    private static async Task<string> CreateSessionAsync(
        ExcelMcpService service,
        string workbookPath,
        bool show = false)
    {
        var response = await service.ProcessAsync(new ServiceRequest
        {
            Command = "session.create",
            Args = JsonSerializer.Serialize(new
            {
                filePath = workbookPath,
                show,
                timeoutSeconds = 120
            }, ServiceProtocol.JsonOptions)
        });
        return GetSessionId(response);
    }

    private static async Task<string> OpenSessionAsync(
        ExcelMcpService service,
        string workbookPath,
        bool show = false)
    {
        var response = await service.ProcessAsync(new ServiceRequest
        {
            Command = "session.open",
            Args = JsonSerializer.Serialize(new
            {
                filePath = workbookPath,
                show,
                timeoutSeconds = 120
            }, ServiceProtocol.JsonOptions)
        });
        return GetSessionId(response);
    }

    private static async Task WriteMarkerAsync(
        ExcelMcpService service,
        string sessionId,
        string marker)
    {
        var response = await service.ProcessAsync(new ServiceRequest
        {
            Command = "range.set-values",
            SessionId = sessionId,
            Args = JsonSerializer.Serialize(new
            {
                sheetName = "Sheet1",
                rangeAddress = "A1",
                overwritePolicy = "allow",
                values = new object?[][] { [marker] }
            }, ServiceProtocol.JsonOptions)
        });
        RequireSuccess(response);
    }

    private static async Task CreateSheetAsync(
        ExcelMcpService service,
        string sessionId,
        string sheetName)
    {
        var response = await service.ProcessAsync(new ServiceRequest
        {
            Command = "sheet.create",
            SessionId = sessionId,
            Args = JsonSerializer.Serialize(new { sheetName }, ServiceProtocol.JsonOptions)
        });
        RequireSuccess(response);
    }

    private static async Task WriteWorkflowValuesAsync(
        ExcelMcpService service,
        string sessionId,
        string sheetName,
        string marker,
        int index)
    {
        var response = await service.ProcessAsync(new ServiceRequest
        {
            Command = "range.set-values",
            SessionId = sessionId,
            Args = JsonSerializer.Serialize(new
            {
                sheetName,
                rangeAddress = "A1:A2",
                overwritePolicy = "allow",
                values = new object?[][] { [marker], [$"File-{index}"] }
            }, ServiceProtocol.JsonOptions)
        });
        RequireSuccess(response);
    }

    private static async Task FormatWorkflowValuesAsync(
        ExcelMcpService service,
        string sessionId,
        string sheetName)
    {
        var response = await service.ProcessAsync(new ServiceRequest
        {
            Command = "rangeformat.format",
            SessionId = sessionId,
            Args = JsonSerializer.Serialize(new
            {
                sheetName,
                rangeAddresses = (string[])["A1:A2"],
                formatOptions = new
                {
                    bold = true
                }
            }, ServiceProtocol.JsonOptions)
        });
        RequireSuccess(response);
    }

    private static async Task<string?> ReadMarkerAsync(
        ExcelMcpService service,
        string sessionId,
        string sheetName = "Sheet1",
        string rangeAddress = "A1")
    {
        var response = await service.ProcessAsync(new ServiceRequest
        {
            Command = "range.get-values",
            SessionId = sessionId,
            Args = JsonSerializer.Serialize(new
            {
                sheetName,
                rangeAddress
            }, ServiceProtocol.JsonOptions)
        });
        RequireSuccess(response);
        using var result = JsonDocument.Parse(response.Result!);
        return result.RootElement.GetProperty("values")[0][0].GetString();
    }

    /// <summary>Reads Sheet1!A1 straight from Excel, for sessions left after the service stopped.</summary>
    private static string? ReadMarker(AttachedWorkbookBatch batch) => batch.Execute((context, _) =>
    {
        Excel.Sheets? sheets = null;
        Excel.Worksheet? sheet = null;
        Excel.Range? cell = null;
        try
        {
            sheets = context.Book.Worksheets;
            sheet = (Excel.Worksheet)sheets["Sheet1"];
            cell = sheet.Range["A1"];
            return cell.Value2 as string;
        }
        finally
        {
            ComUtilities.Release(ref cell);
            ComUtilities.Release(ref sheet);
            ComUtilities.Release(ref sheets);
        }
    });

    private static async Task<ServiceResponse> CloseSessionAsync(
        ExcelMcpService service,
        string sessionId,
        bool save,
        WorkbookSaveState? saveState = null)
    {
        var response = await service.ProcessAsync(new ServiceRequest
        {
            Command = "session.close",
            SessionId = sessionId,
            Args = JsonSerializer.Serialize(new { save }, ServiceProtocol.JsonOptions)
        });
        Assert.True(
            response.Success,
            $"{response.ErrorMessage}{Environment.NewLine}" +
            $"Category: {response.ErrorCategory}, exception: {response.ExceptionType}, HRESULT: {response.HResult ?? "<none>"}{Environment.NewLine}" +
            $"Inner error: {response.InnerError ?? "<none>"}{Environment.NewLine}" +
            $"Pre-save state: {saveState?.ToString() ?? "<not captured>"}{Environment.NewLine}" +
            $"Save evidence: {response.PartialState ?? "<none>"}{Environment.NewLine}" +
            $"Close result: {response.Result ?? "<none>"}");
        Assert.True(string.IsNullOrEmpty(response.ErrorMessage), response.ErrorMessage);
        return response;
    }

    private static WorkbookSaveState CaptureSaveState(
        ExcelMcpService service,
        string sessionId,
        string workbookPath)
    {
        var batch = Assert.IsAssignableFrom<IExcelBatch>(
            service.SessionManager.GetSession(sessionId));
        var excelState = batch.Execute((context, _) => new
        {
            FullName = context.Book.FullName,
            ReadOnly = context.Book.ReadOnly,
            Saved = context.Book.Saved
        });
        var file = new FileInfo(workbookPath);
        file.Refresh();

        var identity = Assert.IsType<ExcelProcessIdentity>(service.SessionManager.GetSessionProcessIdentity(sessionId));
        Assert.Equal(batch.ExcelProcessId, identity.ProcessId);
        return new WorkbookSaveState(
            workbookPath,
            excelState.FullName,
            excelState.ReadOnly,
            excelState.Saved,
            file.Exists,
            file.Exists && file.IsReadOnly,
            file.Exists ? file.Length : null,
            file.Exists ? file.LastWriteTimeUtc : null,
            identity,
            batch.IsExcelProcessAlive());
    }

    private static string GetSessionId(ServiceResponse response)
    {
        RequireSuccess(response);
        using var result = JsonDocument.Parse(response.Result!);
        var sessionId = result.RootElement.GetProperty("sessionId").GetString();
        Assert.False(string.IsNullOrWhiteSpace(sessionId));
        return sessionId!;
    }

    private static void RequireSuccess(ServiceResponse response)
    {
        Assert.True(response.Success, response.ErrorMessage);
        Assert.True(string.IsNullOrEmpty(response.ErrorMessage), response.ErrorMessage);
    }

    private static async Task AssertSessionIdsAsync(ExcelMcpService service, params string[] expected)
    {
        var response = await service.ProcessAsync(new ServiceRequest { Command = "session.list" });
        RequireSuccess(response);
        using var result = JsonDocument.Parse(response.Result!);
        var actual = result.RootElement.GetProperty("sessions").EnumerateArray()
            .Select(item => item.GetProperty("sessionId").GetString()).Order().ToArray();
        Assert.Equal(expected.Order().ToArray(), actual);
        Assert.Equal(expected.Length, service.SessionCount);
    }

    private sealed record WorkflowResult(
        int Index,
        string FilePath,
        string? PersistedValue,
        int ExcelProcessId);

    private sealed record WorkbookSaveState(
        string RequestedPath,
        string ExcelFullName,
        bool ReadOnly,
        bool Saved,
        bool FileExists,
        bool HasReadOnlyAttribute,
        long? FileLength,
        DateTime? LastWriteTimeUtc,
        ExcelProcessIdentity Identity,
        bool ProcessAlive);
}
