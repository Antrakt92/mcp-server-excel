using System.Text.Json;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

public sealed partial class ServiceWorkbookLifecycleTests
{
    // Requires existing local permission to create and load MSForms controls.
    // No controls are clicked and the shape's action is never dispatched.
    [Fact]
    [Trait("RunType", "OnDemand")]
    public async Task ActiveXCaptionRead_CloseReportsCleanNativeExit()
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            var path = Path.Combine(directory, "caption-probe.xlsm");
            var sessionId = await CreateSessionAsync(service, path);
            sessions[sessionId] = 0;
            await SendAsync("vba.import", new { moduleName = "CaptionProbe", vbaCode = CaptionProbeCode });
            await CloseSessionAsync(service, sessionId, save: true);
            sessions.TryRemove(sessionId, out _);

            await RunPhaseAsync("BuildButtons", "created", save: true);
            await RunPhaseAsync(null, null, save: false);
            await RunPhaseAsync("ReadButtons", "First caption|Second caption|UnusedMarker", save: false);

            async Task RunPhaseAsync(string? procedure, string? expected, bool save)
            {
                sessionId = await OpenSessionAsync(service, path);
                sessions[sessionId] = 0;
                await SendAsync("session.enable-macros", new { approved = true, allowReopen = true });
                var batch = Assert.IsType<ExcelBatch>(service.SessionManager.GetSessionForDiagnostics(sessionId));
                var identity = Assert.IsType<ExcelProcessIdentity>(batch.ProcessIdentity);
                using var observer = ExcelNativeProcessObserver.Capture(identity);
                Assert.Equal(ExcelNativeProcessState.Alive, observer.Observe().State);

                var failure = await Record.ExceptionAsync(async () =>
                {
                    if (procedure is null)
                        return; // Same workbook and macro policy, without accessing the controls.
                    var response = await SendAsync("vba.invoke", new { procedureName = $"CaptionProbe.{procedure}" });
                    using var json = JsonDocument.Parse(response.Result!);
                    Assert.Equal("string", json.RootElement.GetProperty("returnKind").GetString());
                    Assert.Equal(expected, json.RootElement.GetProperty("value").GetString());
                    Assert.Equal(identity, batch.ProcessIdentity);
                });

                try
                {
                    await CloseSessionAsync(service, sessionId, save && failure is null);
                    sessions.TryRemove(sessionId, out _);
                }
                catch (Exception ex)
                {
                    failure = PersistentServiceCleanupFailures.Combine(failure, ex);
                }

                var exit = observer.Observe();
                for (var i = 0; i < 100 && exit.State == ExcelNativeProcessState.Alive; i++)
                {
                    await Task.Delay(100);
                    exit = observer.Observe();
                }
                if (exit.State != ExcelNativeProcessState.Exited || exit.ExitCode != 0)
                    failure = PersistentServiceCleanupFailures.Combine(failure, new InvalidOperationException(
                        $"Excel did not exit cleanly after {procedure ?? "control open"}: {exit}"));
                PersistentServiceCleanupFailures.ThrowIfFailed(failure);
            }

            async Task<ServiceResponse> SendAsync(string command, object args)
            {
                var response = await service.ProcessAsync(new ServiceRequest
                {
                    Command = command,
                    SessionId = sessionId,
                    Args = JsonSerializer.Serialize(args, ServiceProtocol.JsonOptions)
                });
                Assert.True(response.Success, $"{command}: {response.ErrorCategory} {response.HResult} {response.ErrorMessage}");
                return response;
            }
        });
    }

    private const string CaptionProbeCode = """
        Option Explicit

        Public Function BuildButtons() As String
            On Error GoTo Failed
            Dim ctl As OLEObject
            Dim i As Long
            With ThisWorkbook.Worksheets(1)
                For i = 1 To 2
                    Set ctl = .OLEObjects.Add(ClassType:="Forms.CommandButton.1", Left:=20, Top:=40 * i, Width:=120, Height:=25)
                    ctl.Name = "ProbeButton" & i
                    ctl.Object.Caption = IIf(i = 1, "First caption", "Second caption")
                    Set ctl = Nothing
                Next i
                With .Shapes.AddShape(msoShapeRectangle, 20, 120, 120, 25)
                    .Name = "ProbeShape"
                    .OnAction = "UnusedMarker"
                End With
            End With
            BuildButtons = "created"
            Exit Function
        Failed:
            BuildButtons = "MSForms setup failed " & Err.Number
        End Function

        Public Function ReadButtons() As String
            On Error GoTo Failed
            With ThisWorkbook.Worksheets(1)
                ReadButtons = .OLEObjects("ProbeButton1").Object.Caption & "|" & .OLEObjects("ProbeButton2").Object.Caption & "|" & .Shapes("ProbeShape").OnAction
            End With
            Exit Function
        Failed:
            ReadButtons = "MSForms read failed " & Err.Number
        End Function

        Public Sub UnusedMarker()
        End Sub
        """;
}
