using System.Text.Json;
using Sbroenne.ExcelMcp.Core.Models;
using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

[Trait("Layer", "Service")]
[Trait("Category", "Unit")]
[Trait("Feature", "ServiceDaemon")]
[Trait("RequiresExcel", "false")]
[Trait("Speed", "Fast")]
public sealed class CompletionRecordingFailureTests
{
    [Fact]
    public void CompletionRecordingFailure_KeepsConfirmedTransferTargetWhenSourceIsBusy()
    {
        var request = new ServiceRequest { Command = "sheet.move-to-file" };
        var response = new ServiceResponse
        {
            Success = false,
            Command = request.Command,
            ErrorCategory = "Busy",
            PartialState = """{"targetSaveConfirmed":true}"""
        };

        foreach (var layer in new[] { "worker", "controller" })
        {
            response = response.WithCompletionFailure(request, new IOException(layer));
            var outcome = response.ReadCommandResult(request);
            Assert.False(outcome.Success);
            Assert.True(outcome.MustStopBatch);
            Assert.True(ServiceResponse.StopBatchAfterFailure(request.Command, null, outcome));
            Assert.False(outcome.CompletionUnconfirmed);
            Assert.True(outcome.PartialState!["targetSaveConfirmed"]!.GetValue<bool>());
            Assert.Null(outcome.PartialState["save"]);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    [InlineData(null)]
    public void CompletionRecordingFailure_KeepsPendingEditsVisibleAndStopsTheBatch(bool? reported)
    {
        var request = new ServiceRequest { Command = "session.save", SessionId = "target" };
        var evidence = new { hasUnsavedChanges = true, excelReportedSaveSucceeded = reported };
        var response = new ServiceResponse
        {
            Success = false,
            Command = request.Command,
            SessionId = request.SessionId,
            PartialState = JsonSerializer.Serialize(new { save = evidence })
        };

        foreach (var layer in new[] { "worker", "controller" })
        {
            response = response.WithCompletionFailure(request, new IOException(layer));
            var outcome = response.ReadCommandResult(request);
            Assert.False(outcome.Success);
            Assert.True(outcome.MustStopBatch);
            Assert.False(outcome.CompletionUnconfirmed);
            Assert.Equal("completed", outcome.PartialState!["outcome"]!.GetValue<string>());
            Assert.Equal(JsonSerializer.Serialize(evidence), outcome.PartialState["save"]!.ToJsonString());
        }
    }

    [Theory]
    [InlineData(false, "Timeout", null, null, true)]
    [InlineData(false, "Cancelled", null, null, true)]
    [InlineData(false, "ExcelDisconnected", null, "{\"outcome\":\"completed\"}", true)]
    [InlineData(false, "ServiceUnavailable", null, "{\"outcome\":\"unknown\"}", true)]
    [InlineData(true, null, "{\"success\":false,\"errorCategory\":\"Timeout\"}", null, true)]
    [InlineData(false, "ComInterop", null, "{\"outcome\":\"completed\"}", false)]
    [InlineData(true, null, "{\"success\":true}", null, false)]
    [InlineData(true, null, "{", null, true)]
    [InlineData(true, null, "{\"success\":true,\"success\":false}", null, true)]
    public void CompletionRecordingFailure_PreservesTheBatchStopDecision(
        bool delivered, string? category, string? result, string? partialState, bool mustStop)
    {
        var request = new ServiceRequest { Command = "vba.run", SessionId = "target" };
        var original = new ServiceResponse
        {
            Success = delivered,
            Command = request.Command,
            SessionId = request.SessionId,
            ErrorCategory = category,
            Result = result,
            PartialState = partialState
        };

        var wrapped = original.WithCompletionFailure(request, new IOException("Could not record workbook ownership."));
        var batchOutcome = ResultJson.Read(wrapped.Result, request.Command, wrapped.Success,
            wrapped.ErrorMessage, wrapped.ErrorCategory, wrapped.SessionId, wrapped.ExceptionType,
            wrapped.HResult, wrapped.InnerError, wrapped.PartialState);

        Assert.False(batchOutcome.Success);
        Assert.Equal(mustStop, batchOutcome.CompletionUnconfirmed);
        Assert.Equal("ServiceUnavailable", batchOutcome.Error!["category"]!.GetValue<string>());
        using var state = JsonDocument.Parse(wrapped.PartialState!);
        Assert.Equal(mustStop ? "unknown" : "completed", state.RootElement.GetProperty("outcome").GetString());
        Assert.True(JsonElement.DeepEquals(JsonSerializer.SerializeToElement(original, ServiceProtocol.JsonOptions),
            state.RootElement.GetProperty("response")));
    }

    [Theory]
    [InlineData("session.open", "{}")]
    [InlineData("session.create", """{"sessionId":"other"}""")]
    [InlineData("session.attach", """{"sessionId":"opened","workbook_session_id":"other"}""")]
    public void StartupReceipt_StaysUnknownWhenRecordingAnInvalidStartupFails(string command, string payload)
    {
        var request = new ServiceRequest { Command = command };
        var original = new ServiceResponse { Success = true, SessionId = "opened", Result = payload };
        var worker = original.WithCompletionFailure(request, new IOException("Worker publication failed."));
        var controller = worker.WithCompletionFailure(request, new IOException("Controller publication failed."));

        Assert.True(original.ReadCommandResult(command).CompletionUnconfirmed);
        Assert.True(worker.ReadCommandResult(command).CompletionUnconfirmed);
        Assert.True(controller.ReadCommandResult(command).CompletionUnconfirmed);
        Assert.False(worker.ReadCompletionFailure()!.Value.CompletionKnown);
        Assert.False(controller.ReadCompletionFailure()!.Value.CompletionKnown);
        Assert.Equal(payload, worker.ReadCompletionFailure()!.Value.Response.Result);
    }

    [Theory]
    [InlineData("session.open", null, "opened", true, "opened")]
    [InlineData("session.create", null, "created", true, "created")]
    [InlineData("session.attach", null, "attached", true, "attached")]
    [InlineData("session.open", null, "retained", false, "retained")]
    [InlineData("session.open", "previous", "opened", true, "opened")]
    [InlineData("session.create", "previous", "created", true, "created")]
    [InlineData("session.attach", "previous", "attached", true, "attached")]
    [InlineData("session.open", "previous", "retained", false, "retained")]
    [InlineData("session.open", "previous", null, false, null)]
    [InlineData("session.save", "requested", "requested", true, "requested")]
    [InlineData("session.save", "requested", "different", true, "requested")]
    [InlineData("session.test", null, null, false, null)]
    public void CompletionRecordingFailure_PreservesTheKnownSession(
        string command, string? requestedSession, string? returnedSession, bool success, string? expectedSession)
    {
        var request = new ServiceRequest { Command = command, SessionId = requestedSession };
        var original = new ServiceResponse
        {
            Success = success,
            Command = command,
            SessionId = returnedSession,
            Result = !success ? null : command == "session.save"
                ? """{"success":true,"saved":true}""" : JsonSerializer.Serialize(new { success, sessionId = returnedSession }),
            ErrorCategory = success ? null : "Busy",
            PartialState = success ? null : """{"outcome":"unknown"}"""
        };

        var workerFailure = original.WithCompletionFailure(request, new IOException("Worker publication failed."));
        var controllerFailure = workerFailure.WithCompletionFailure(request, new IOException("Controller publication failed."));

        Assert.Equal(expectedSession, workerFailure.SessionId);
        Assert.Equal(expectedSession, controllerFailure.SessionId);
        Assert.Equal("ServiceUnavailable", controllerFailure.ErrorCategory);
        Assert.False(controllerFailure.Success);
        var retainedWorkerFailure = controllerFailure.ReadCompletionFailure();
        Assert.NotNull(retainedWorkerFailure);
        var retainedOriginal = retainedWorkerFailure.Value.Response.ReadCompletionFailure();
        Assert.NotNull(retainedOriginal);
        var sessionMismatch = command == "session.save" && requestedSession != returnedSession;
        Assert.Equal(success && !sessionMismatch, retainedOriginal.Value.CompletionKnown);
        Assert.Equal(returnedSession, retainedOriginal.Value.Response.SessionId);
    }
}
