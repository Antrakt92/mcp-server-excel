using System.Text.Json;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Service.Tests;

public sealed partial class ServiceWorkbookLifecycleTests
{
    private static void PrepareSaveMarkerWorkbook(ExcelBatch batch) =>
        batch.Execute((context, _) =>
        {
            context.Book.EnableAutoRecover = false;
            // Marker helpers use Sheet1, while Excel localizes the default sheet name.
            Excel.Sheets? sheets = null;
            Excel.Worksheet? first = null;
            try
            {
                sheets = context.Book.Worksheets;
                first = (Excel.Worksheet)sheets[1];
                if (first.Name != "Sheet1")
                    first.Name = "Sheet1";
            }
            finally
            {
                ComUtilities.Release(ref first);
                ComUtilities.Release(ref sheets);
            }
        });

    [Theory]
    [InlineData("session.save")]
    [InlineData("session.close")]
    [InlineData("workbook.save-as")]
    public Task WorkbookBeforeSave_VbaVetoKeepsPendingEditAndOriginalFile(string command) =>
        CheckVbaSaveVetoAsync(command, markSaved: false, eventsEnabled: true);

    [Theory]
    [InlineData("session.save", true)]
    [InlineData("session.close", true)]
    [InlineData("session.save", false)]
    [InlineData("session.close", false)]
    public Task WorkbookBeforeSave_MarkedSavedVetoVersusDisabledEvents(string command, bool eventsEnabled) =>
        CheckVbaSaveVetoAsync(command, markSaved: true, eventsEnabled);

    private static Task CheckVbaSaveVetoAsync(string command, bool markSaved, bool eventsEnabled) =>
        RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var path = Path.Join(directory, "before-save.xlsm");
            var author = await CreateSessionAsync(service, path);
            sessions[author] = 0;
            var authorBatch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(author));
            var authorProcess = Assert.IsType<ExcelProcessIdentity>(authorBatch.ProcessIdentity);
            PrepareSaveMarkerWorkbook(authorBatch);
            await WriteMarkerAsync(service, author, "baseline");
            // Only veto the requested edit. Saving the fixture itself must succeed.
            var vbaCode = $"""
                Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
                    With Me.Worksheets(1)
                        If .Range("A1").Value2 = "pending" Then
                            Cancel = True
                            .Range("B1").Value2 = .Range("B1").Value2 & "veto"
                            {(markSaved ? "Me.Saved = True" : string.Empty)}
                        End If
                    End With
                End Sub
                """;
            authorBatch.Execute((context, _) => PersistentServiceVbaFixture.AddEventCode(context.Book, vbaCode));
            await CloseSessionAsync(service, author, save: true);
            sessions.TryRemove(author, out _);
            var baseline = await HashPhysicalWorkbookAsync(path);

            var session = await OpenSessionAsync(service, path);
            sessions[session] = 0;
            var enabled = await SendSecurityAsync(service, session, "enable-macros", new { approved = true, allowReopen = true });
            RequireSuccess(enabled);
            using var payload = JsonDocument.Parse(enabled.Result!);
            Assert.True(payload.RootElement.GetProperty("security").GetProperty("reopened").GetBoolean());
            var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(session));
            Assert.NotEqual(authorProcess, Assert.IsType<ExcelProcessIdentity>(batch.ProcessIdentity));
            batch.Execute((context, _) => { context.Book.EnableAutoRecover = false; });
            Assert.Equal("baseline", await ReadMarkerAsync(service, session));
            await WriteMarkerAsync(service, session, "pending");
            Assert.Null(await ReadMarkerAsync(service, session, rangeAddress: "B1"));
            Assert.False(batch.Execute((context, _) => context.Book.Saved));
            Assert.True(batch.Execute((context, _) => context.App.EnableEvents));
            // In the control cases the same fixture must save normally without firing either event.
            if (!eventsEnabled)
                batch.Execute((context, _) => { context.App.EnableEvents = false; });
            Assert.Equal(eventsEnabled, batch.Execute((context, _) => context.App.EnableEvents));

            var response = await service.ProcessAsync(new ServiceRequest
            {
                Command = command,
                SessionId = session,
                Args = command switch
                {
                    "session.close" => """{"save":true}""",
                    "workbook.save-as" => JsonSerializer.Serialize(new { targetPath = path, overwrite = true }),
                    _ => null
                }
            });

            if (eventsEnabled)
            {
                Assert.Equal(baseline, await HashPhysicalWorkbookAsync(path));
                Assert.False(response.Success, $"{command} reported success, but the file is unchanged after Workbook_BeforeSave cancelled the write.");
                Assert.Same(batch, service.SessionManager.GetSession(session));
                Assert.Equal(markSaved, batch.Execute((context, _) => context.Book.Saved));
                Assert.Equal("pending", await ReadMarkerAsync(service, session));
                Assert.Equal("veto", await ReadMarkerAsync(service, session, rangeAddress: "B1"));
                using var state = JsonDocument.Parse(Assert.IsType<string>(response.PartialState));
                var save = state.RootElement.GetProperty("save");
                Assert.Equal(!markSaved, save.GetProperty("hasUnsavedChanges").GetBoolean());
                Assert.True(save.GetProperty("excelReportedSaveSucceeded").ValueKind is JsonValueKind.Null or JsonValueKind.False);
                Assert.False(state.RootElement.TryGetProperty("initialSaveConfirmed", out _));
                if (markSaved)
                {
                    Assert.Equal("unknown", state.RootElement.GetProperty("outcome").GetString());
                    Assert.True(response.ReadCommandResult(command, requestSessionId: session,
                        closeWithSave: command == "session.close").CompletionUnconfirmed);
                }
                else
                    Assert.Contains("unsaved changes", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
            }
            else
            {
                RequireSuccess(response);
                using var result = JsonDocument.Parse(Assert.IsType<string>(response.Result));
                Assert.True(result.RootElement.GetProperty("saved").GetBoolean());
                Assert.Null(response.PartialState);
                if (command == "session.save")
                {
                    Assert.Same(batch, service.SessionManager.GetSession(session));
                    Assert.False(batch.Execute((context, _) => context.App.EnableEvents));
                    Assert.True(batch.Execute((context, _) => context.Book.Saved));
                    Assert.Null(await ReadMarkerAsync(service, session, rangeAddress: "B1"));
                    batch.Execute((context, _) => { context.App.EnableEvents = true; });
                }
                else
                    Assert.DoesNotContain(session, service.SessionManager.ActiveSessionIds);
            }

            if (eventsEnabled || command == "session.save")
                await CloseSessionAsync(service, session, save: false);
            sessions.TryRemove(session, out _);
            var savedHash = await HashPhysicalWorkbookAsync(path);
            Assert.Equal(eventsEnabled, baseline.AsSpan().SequenceEqual(savedHash));
            var reopened = await OpenSessionAsync(service, path);
            sessions[reopened] = 0;
            Assert.Equal(eventsEnabled ? "baseline" : "pending", await ReadMarkerAsync(service, reopened));
            Assert.Null(await ReadMarkerAsync(service, reopened, rangeAddress: "B1"));
        });

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(true, false, false)]
    [InlineData(false, true, false)]
    [InlineData(false, false, true)]
    [InlineData(true, false, true)]
    [InlineData(false, true, true)]
    public async Task Save_WhenWorkbookRemainsDirty_SeparatesExcelWriteReportAndSessionState(bool attached, bool veto, bool close)
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            const string baselineMarker = "Saved baseline";
            const string requestedMarker = "Changes requested for save";
            var path = Path.Join(directory, "save-evidence.xlsx");
            var owner = await CreateSessionAsync(service,
                attached ? Path.Join(directory, "attachment-host.xlsx") : path);
            sessions[owner] = 0;
            var session = owner;
            if (attached)
            {
                var ownerBatch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSession(owner));
                var identity = Assert.IsType<ExcelProcessIdentity>(ownerBatch.ProcessIdentity);
                var name = ownerBatch.Execute((context, _) => AddReviewWorkbook(context.App));
                session = await AttachReviewWorkbookAsync(service, await DiscoverReviewWorkbookAsync(service, name, identity));
                sessions[session] = 0;
                RequireSuccess(await service.ProcessAsync(new ServiceRequest
                {
                    Command = "workbook.save-as",
                    SessionId = session,
                    Args = JsonSerializer.Serialize(new { targetPath = path }, ServiceProtocol.JsonOptions)
                }));
            }

            var batch = Assert.IsAssignableFrom<IExcelBatch>(service.SessionManager.GetSession(session));
            batch.Execute((context, _) => { context.Book.EnableAutoRecover = false; });
            var saveRequest = new ServiceRequest { Command = "session.save", SessionId = session };
            await WriteMarkerAsync(service, session, baselineMarker);
            RequireSuccess(await service.ProcessAsync(saveRequest));
            var savedHash = await HashPhysicalWorkbookAsync(path);
            await WriteMarkerAsync(service, session, requestedMarker);

            var callbackCount = 0;
            Excel.AppEvents_WorkbookAfterSaveEventHandler afterSave = (workbook, success) =>
            {
                if (!string.Equals(workbook.FullName, path, StringComparison.OrdinalIgnoreCase) || !success)
                    return;
                callbackCount++;
                WriteLateCloseSaveMarker(workbook);
            };
            Excel.AppEvents_WorkbookBeforeSaveEventHandler beforeSave =
                (Excel.Workbook workbook, bool _, ref bool cancel) =>
                {
                    if (!string.Equals(workbook.FullName, path, StringComparison.OrdinalIgnoreCase))
                        return;
                    callbackCount++;
                    cancel = true;
                };
            batch.Execute((context, _) =>
            {
                if (veto)
                    context.App.WorkbookBeforeSave += beforeSave;
                else
                    context.App.WorkbookAfterSave += afterSave;
            });
            try
            {
                var response = await service.ProcessAsync(close
                    ? new ServiceRequest { Command = "session.close", SessionId = session, Args = """{"save":true}""" }
                    : saveRequest);
                Assert.False(response.Success);
                Assert.Equal(1, callbackCount);
                Assert.Same(batch, service.SessionManager.GetSession(session));
                Assert.False(batch.Execute((context, _) => context.Book.Saved));
                Assert.Equal(veto ? requestedMarker : LateCloseSaveMarker, await ReadMarkerAsync(service, session));
                var afterSaveHash = await HashPhysicalWorkbookAsync(path);
                var changedOnDisk = !savedHash.AsSpan().SequenceEqual(afterSaveHash);
                Assert.Equal(!veto, changedOnDisk);
                Assert.DoesNotContain("was not saved", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
                using var state = JsonDocument.Parse(Assert.IsType<string>(response.PartialState));
                Assert.False(state.RootElement.TryGetProperty("initialSaveConfirmed", out _));
                var save = state.RootElement.GetProperty("save");
                Assert.True(save.GetProperty("hasUnsavedChanges").GetBoolean());
                Assert.False(save.TryGetProperty("observationError", out _));
                var reported = save.GetProperty("excelReportedSaveSucceeded");
                if (veto)
                    Assert.True(reported.ValueKind is JsonValueKind.Null or JsonValueKind.False);
                else
                    Assert.True(reported.GetBoolean());
            }
            finally
            {
                batch.Execute((context, _) =>
                {
                    if (veto)
                        context.App.WorkbookBeforeSave -= beforeSave;
                    else
                        context.App.WorkbookAfterSave -= afterSave;
                });
            }

            await CloseSessionAsync(service, session, save: false);
            sessions.TryRemove(session, out _);
            var reopened = await OpenSessionAsync(service, path);
            sessions[reopened] = 0;
            Assert.Equal(veto ? baselineMarker : requestedMarker, await ReadMarkerAsync(service, reopened));
        });
    }
}
