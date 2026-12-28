using System.Runtime.InteropServices;
using System.Text.Json;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Commands.Range;
using Sbroenne.ExcelMcp.Core.Commands.Table;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Service.Workers;
using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

[Trait("Layer", "Service")]
[Trait("Category", "Unit")]
[Trait("Feature", "ServiceDaemon")]
[Trait("RequiresExcel", "false")]
[Trait("Speed", "Fast")]
public sealed class OperationReceiptsTests
{
    [Fact]
    public void RecordedWorkerPhaseAndLateExitAreBoundToTheOriginalOperationAndProcess()
    {
        var clock = new ReceiptClock();
        var receipts = new OperationReceipts(clock);
        var id = Guid.NewGuid();
        var session = Guid.NewGuid().ToString("N");
        const string command = "vba.invoke";
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, command, session, out var operation));
        receipts.RecordRequestedProcedure(operation, """{"procedureName":"TimeLogs.CommitThenRefresh","arguments":[{"value":"private fixture value"}]}""");
        Assert.Equal("controllerAccepted", Lookup(receipts, id, session).GetProperty("operationEvidence").GetProperty("phase").GetString());

        var self = WorkerProcess.Current;
        var excel = new ExcelProcessIdentity(123, 134_381_234_567_890_123);
        var worker = new WorkerRegistration("test-pipe", self, self, "generation", WorkerRegistry.Build, excel);
        var admitted = new WorkerOperationEvidence(id.ToString("N"), operation.DispatchId.ToString("N"),
            command, session, excel, WorkerOperationEvidence.AdmittedPhase);
        receipts.BindWorker(operation, worker, null);
        receipts.ObserveWorkerEvidence(worker with { Generation = "earlier", OperationEvidence = admitted });
        receipts.ObserveWorkerEvidence(worker with { OperationEvidence = admitted with { SessionId = Guid.NewGuid().ToString("N") } });
        receipts.ObserveWorkerEvidence(worker with { OperationEvidence = admitted with { OperationId = Guid.NewGuid().ToString("N") } });
        Assert.Equal("controllerDispatchStarted", Lookup(receipts, id, session).GetProperty("operationEvidence").GetProperty("phase").GetString());

        receipts.ObserveWorkerEvidence(worker with { OperationEvidence = admitted });
        Assert.Equal("workerAdmitted", Lookup(receipts, id, session).GetProperty("operationEvidence").GetProperty("phase").GetString());
        var original = new ServiceResponse
        {
            ErrorCategory = "ExcelDisconnected",
            ExceptionType = "COMException",
            HResult = "0x800706BE",
            PartialState = """{"outcome":"unknown"}"""
        };
        var request = new ServiceRequest { Command = command, SessionId = session };
        receipts.Complete(operation, original.WithCompletionFailure(request, new IOException("worker bookkeeping"))
            .WithCompletionFailure(request, new InvalidOperationException("controller bookkeeping")));

        var response = admitted.WithResponse(original);
        receipts.ObserveWorkerEvidence(worker with { OperationEvidence = response });
        receipts.ObserveWorkerEvidence(worker with { OperationEvidence = admitted });
        receipts.ObserveNativeExit(new(excel with { StartedAtUtcFileTime = 456 }, ExcelNativeProcessState.Exited, 0, null));
        var before = Lookup(receipts, id, session);
        Assert.False(before.GetProperty("operationEvidence").TryGetProperty("nativeExit", out _));
        receipts.ObserveNativeExit(new(excel, ExcelNativeProcessState.Exited, null, null));
        receipts.ObserveNativeExit(new(excel, ExcelNativeProcessState.Exited, null, 5));
        receipts.ObserveNativeExit(new(excel, ExcelNativeProcessState.Exited, null, 87));
        receipts.ObserveNativeExit(new(excel, ExcelNativeProcessState.Exited, null, null));
        var exitWithoutCode = Lookup(receipts, id, session).GetProperty("operationEvidence").GetProperty("nativeExit");
        Assert.Equal(JsonValueKind.Null, exitWithoutCode.GetProperty("exitCode").ValueKind);
        Assert.Equal(JsonValueKind.Null, exitWithoutCode.GetProperty("exitCodeHex").ValueKind);
        Assert.Equal(JsonValueKind.Null, exitWithoutCode.GetProperty("exitedAtUtc").ValueKind);
        Assert.Equal(5, exitWithoutCode.GetProperty("nativeError").GetInt32());
        var observedAt = new DateTimeOffset(2026, 11, 24, 2, 45, 8, TimeSpan.Zero);
        receipts.ObserveNativeExit(new(excel, ExcelNativeProcessState.Exited, null, 5, observedAt));
        receipts.ObserveNativeExit(new(excel, ExcelNativeProcessState.Exited, 0xC0000005u, null));
        receipts.ObserveNativeExit(new(excel, ExcelNativeProcessState.Exited, 0, null));

        var after = Lookup(receipts, id, session);
        Assert.Equal("unknown", after.GetProperty("state").GetString());
        Assert.Equal(before.GetProperty("finishedAt").GetString(), after.GetProperty("finishedAt").GetString());
        Assert.Equal("ExcelDisconnected", after.GetProperty("result").GetProperty("errorCategory").GetString());
        Assert.Contains("controller bookkeeping", after.GetProperty("recordingError").GetString(), StringComparison.Ordinal);
        var evidence = after.GetProperty("operationEvidence");
        Assert.Equal("TimeLogs.CommitThenRefresh", evidence.GetProperty("requestedProcedure").GetString());
        Assert.DoesNotContain("private fixture value", after.GetRawText(), StringComparison.Ordinal);
        Assert.Equal("serviceResponseRecorded", evidence.GetProperty("phase").GetString());
        Assert.Equal("134381234567890123", evidence.GetProperty("startedAtUtcFileTime").GetString());
        Assert.Equal("0x800706BE", evidence.GetProperty("workerFailure").GetProperty("hresult").GetString());
        Assert.Equal("0x800706BE", evidence.GetProperty("initialFailure").GetProperty("hresult").GetString());
        Assert.Equal(0xC0000005u, evidence.GetProperty("nativeExit").GetProperty("exitCode").GetUInt32());
        Assert.Equal("0xC0000005", evidence.GetProperty("nativeExit").GetProperty("exitCodeHex").GetString());
        Assert.Equal(observedAt, evidence.GetProperty("nativeExit").GetProperty("exitedAtUtc").GetDateTimeOffset());
        Assert.Equal(OperationReceipts.Admission.Duplicate, receipts.TryBegin(id, command, session, out _));

        clock.Now += TimeSpan.FromMinutes(15);
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, command, session, out var reused));
        receipts.BindWorker(reused, worker, null);
        receipts.ObserveWorkerEvidence(worker with { OperationEvidence = response });
        Assert.Equal("controllerDispatchStarted", Lookup(receipts, id, session).GetProperty("operationEvidence").GetProperty("phase").GetString());
        receipts.ObserveWorkerEvidence(worker with { OperationEvidence = admitted with { DispatchId = reused.DispatchId.ToString("N") } });
        Assert.Equal("workerAdmitted", Lookup(receipts, id, session).GetProperty("operationEvidence").GetProperty("phase").GetString());
    }

    [Theory]
    [InlineData("vba.invoke", """{"procedureName":"Book.xlsm!Module.Run"}""")]
    [InlineData("vba.invoke", """{"procedureName":"Module.Run","ProcedureName":"Other.Run"}""")]
    [InlineData("vba.invoke", """{"ProcedureName":"Module.Run"}""")]
    [InlineData("vba.invoke", """{"procedureName":"Module..Run"}""")]
    [InlineData("vba.invoke", """{"procedureName":null}""")]
    [InlineData("vba.invoke", """{"procedureName":"Module.Run\n"}""")]
    [InlineData("vba.invoke", """{"procedureName":""")]
    [InlineData("session.save", """{"procedureName":"Module.Run"}""")]
    public void ProcedureMetadataOmitsUnrecognizedSelectorsWithoutReplacingTheFailure(string command, string args)
    {
        var receipts = new OperationReceipts();
        var id = Guid.NewGuid();
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, command, "session", out var operation));
        receipts.RecordRequestedProcedure(operation, args);
        var failure = new ServiceResponse { ErrorCategory = "InvalidInput", ErrorMessage = "The original failure." };
        var response = receipts.IncludeEvidenceInFailure(operation, failure);
        Assert.Equal(failure.ErrorMessage, response.ErrorMessage);
        using var partial = JsonDocument.Parse(response.PartialState!);
        Assert.False(partial.RootElement.GetProperty("diagnostics").GetProperty("operationEvidence")
            .TryGetProperty("requestedProcedure", out _));
        Assert.False(Lookup(receipts, id, "session").GetProperty("operationEvidence")
            .TryGetProperty("requestedProcedure", out _));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task MissingLateReplyPreservesInitialFailureAndUnknownState(bool transportFault)
    {
        using var controller = new ExcelController(launcher: new("unused.exe", []));
        const System.Reflection.BindingFlags hidden = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic;
        var receipts = Assert.IsType<OperationReceipts>(typeof(ExcelController).GetField("_operationReceipts", hidden)!.GetValue(controller));
        var id = Guid.NewGuid();
        var session = Guid.NewGuid().ToString("N");
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, "vba.invoke", session, out var operation));
        var original = new ServiceResponse
        {
            ErrorCategory = "Timeout",
            ExceptionType = "TimeoutException",
            ErrorMessage = "Waiting on Excel.",
            PartialState = """{"outcome":"unknown"}"""
        };
        var wrapped = original.WithCompletionFailure(new ServiceRequest { Command = "vba.invoke", SessionId = session },
            new IOException("Could not record the timeout"));
        receipts.ObserveInitialFailure(operation, wrapped);
        var late = transportFault
            ? Task.FromException<ServiceResponse?>(new IOException("Lost late worker response"))
            : Task.FromResult<ServiceResponse?>(null);
        var capture = typeof(ExcelController).GetMethod("RecordLateOutcomeAsync", hidden)!;
        await (Task)capture.Invoke(controller, [operation, late, wrapped])!;
        var receipt = Lookup(receipts, id, session);
        Assert.Equal("unknown", receipt.GetProperty("state").GetString());
        Assert.Equal("Timeout", receipt.GetProperty("result").GetProperty("errorCategory").GetString());
        Assert.Equal("TimeoutException", receipt.GetProperty("operationEvidence").GetProperty("initialFailure")
            .GetProperty("exceptionType").GetString());
    }

    [Fact]
    public async Task LateSaveReceiptRetainsTheFirstConfirmedBlockerAndTheInitialTimeout()
    {
        using var controller = new ExcelController(launcher: new("unused.exe", []));
        const System.Reflection.BindingFlags hidden = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic;
        var receipts = Assert.IsType<OperationReceipts>(typeof(ExcelController).GetField("_operationReceipts", hidden)!.GetValue(controller));
        var id = Guid.NewGuid();
        var session = Guid.NewGuid().ToString("N");
        const string command = "session.save";
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, command, session, out var operation));

        var started = operation.StartedAt.UtcDateTime;
        var firstObservation = started.AddSeconds(1);
        var original = BlockerResponse(command, session, command, "vbeModal", started, firstObservation);
        var wrapped = original.WithCompletionFailure(new ServiceRequest { Command = command, SessionId = session },
            new IOException("Could not record the timeout"));
        receipts.ObserveInitialFailure(operation, wrapped);
        receipts.ObserveInitialFailure(operation,
            BlockerResponse(command, session, command, "officeModal", started, firstObservation.AddSeconds(1)));

        var before = Lookup(receipts, id, session);
        Assert.Equal("pending", before.GetProperty("state").GetString());
        Assert.Equal("vbeModal", before.GetProperty("operationEvidence").GetProperty("firstBlocker").GetProperty("kind").GetString());

        var saved = Task.FromResult<ServiceResponse?>(new ServiceResponse { Success = true, Result = """{"success":true,"saved":true}""" });
        var capture = typeof(ExcelController).GetMethod("RecordLateOutcomeAsync", hidden)!;
        await (Task)capture.Invoke(controller, [operation, saved, wrapped])!;

        var receipt = Lookup(receipts, id, session);
        Assert.Equal("completed", receipt.GetProperty("state").GetString());
        Assert.True(receipt.GetProperty("result").GetProperty("saved").GetBoolean());
        Assert.Contains("Could not record the timeout", receipt.GetProperty("recordingError").GetString(), StringComparison.Ordinal);
        var evidence = receipt.GetProperty("operationEvidence");
        Assert.Equal("TimeoutException", evidence.GetProperty("initialFailure").GetProperty("exceptionType").GetString());
        var blocker = evidence.GetProperty("firstBlocker");
        Assert.Equal("vbeModal", blocker.GetProperty("kind").GetString());
        Assert.Equal(firstObservation, blocker.GetProperty("observedAtUtc").GetDateTime());
        Assert.Equal(["kind", "observedAtUtc"], blocker.EnumerateObject().Select(property => property.Name).ToArray());
        Assert.DoesNotContain("private fixture dialog text", receipt.GetRawText(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("session.save", "session.save", "session.save", "source", "officeModal", 0, 1, true)]
    [InlineData("vba.invoke", "vba.invoke", "vba.invoke", "source", "vbeModal", 0, 1, true)]
    [InlineData("vba.invoke", "vba.invoke", "session.save", "source", "vbeModal", 0, 1, false)]
    [InlineData("table.append", "table.append", "table.append", "source", "officeModal", 0, 1, false)]
    [InlineData("session.save", "session.close", "session.save", "source", "vbeModal", 0, 1, false)]
    [InlineData("session.save", "session.save", "session.close", "source", "vbeModal", 0, 1, false)]
    [InlineData("session.save", "session.save", "session.save", "other", "vbeModal", 0, 1, false)]
    [InlineData("session.save", "session.save", "session.save", "source", "unknown", 0, 1, false)]
    [InlineData("session.save", "session.save", "session.save", "source", "vbeModal", -1, 1, false)]
    [InlineData("session.save", "session.save", "session.save", "source", "vbeModal", 0, -1, false)]
    public void OnlyMatchingSupportedOperationSuppliesBoundedDialogEvidence(
        string receiptCommand, string responseCommand, string statusCommand, string responseSession,
        string kind, int startOffset, int observedOffset, bool accepted)
    {
        var clock = new ReceiptClock();
        var receipts = new OperationReceipts(clock);
        var id = Guid.NewGuid();
        const string session = "source";
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, receiptCommand, session, out var operation));

        var utc = clock.Now.UtcDateTime;
        var response = BlockerResponse(responseCommand, responseSession, statusCommand, kind,
            utc.AddSeconds(startOffset), utc.AddSeconds(observedOffset));
        receipts.ObserveInitialFailure(operation, response);
        var evidence = Lookup(receipts, id, session).GetProperty("operationEvidence");

        Assert.Equal("Timeout", evidence.GetProperty("initialFailure").GetProperty("category").GetString());
        Assert.Equal(accepted, evidence.TryGetProperty("firstBlocker", out var blocker));
        if (accepted)
        {
            Assert.Equal(kind, blocker.GetProperty("kind").GetString());
            Assert.Equal(utc.AddSeconds(observedOffset), blocker.GetProperty("observedAtUtc").GetDateTime());
        }
    }

    [Fact]
    public void SaveBlockerRequiresAnExplicitUtcTimestamp()
    {
        var receipts = new OperationReceipts(new ReceiptClock());
        var id = Guid.NewGuid();
        const string session = "target";
        const string command = "session.save";
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, command, session, out var operation));
        var utc = operation.StartedAt.UtcDateTime;
        var observed = DateTime.SpecifyKind(utc.AddSeconds(1), DateTimeKind.Unspecified);
        receipts.ObserveInitialFailure(operation, BlockerResponse(command, session, command, "vbeModal", utc, observed));
        Assert.False(Lookup(receipts, id, session).GetProperty("operationEvidence").TryGetProperty("firstBlocker", out _));
    }

    private static ServiceResponse BlockerResponse(
        string command, string session, string statusCommand, string kind, DateTime started, DateTime observed) => new()
        {
            Command = command,
            SessionId = session,
            ErrorCategory = "Timeout",
            ExceptionType = "TimeoutException",
            ErrorMessage = "Waiting on Excel.",
            PartialState = JsonSerializer.Serialize(new
            {
                operation = new
                {
                    command = statusCommand,
                    startedAtUtc = started,
                    firstBlocker = new { kind, observedAtUtc = observed, text = "private fixture dialog text" }
                }
            })
        };

    [Fact]
    public void Controller_RecoversRecordedEvidenceOnlyFromTheKnownWorkerGeneration()
    {
        const System.Reflection.BindingFlags hidden = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic;
        var directory = Directory.CreateTempSubdirectory("excelmcp-receipt-recovery-");
        var registry = new WorkerRegistry(directory.FullName);
        using var controller = new ExcelController(launcher: new("unused.exe", []), registry: registry);
        var receipts = Assert.IsType<OperationReceipts>(typeof(ExcelController).GetField("_operationReceipts", hidden)!.GetValue(controller));
        var generation = Assert.IsType<string>(typeof(ExcelController).GetField("_generation", hidden)!.GetValue(controller));
        var capture = typeof(ExcelController).GetMethod("CaptureRetainedOperationEvidence", hidden)!;
        var id = Guid.NewGuid();
        var session = Guid.NewGuid().ToString("N");
        const string command = "vba.invoke";
        var process = WorkerProcess.Current;
        var excel = new ExcelProcessIdentity(123, 134_381_234_567_890_123);
        var owner = new WorkerRegistration($"excelmcp-worker-{Guid.NewGuid():N}", process, process, generation, WorkerRegistry.Build, excel);
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, command, session, out var operation));
        receipts.BindWorker(operation, owner, null);
        var saved = owner with
        {
            OperationEvidence = new(id.ToString("N"), operation.DispatchId.ToString("N"), command, session, excel,
                WorkerOperationEvidence.ResponsePhase,
                "ExcelDisconnected", "COMException", "0x800706BE"),
            LastExcelObservation = new(excel, ExcelNativeProcessState.Exited, 0xC0000005u, null)
        };
        try
        {
            registry.Write(saved with { Generation = "previous-controller" });
            capture.Invoke(controller, [owner]);
            var before = Lookup(receipts, id, session).GetProperty("operationEvidence");
            Assert.Equal("controllerDispatchStarted", before.GetProperty("phase").GetString());
            Assert.False(before.TryGetProperty("nativeExit", out _));

            registry.Write(saved);
            capture.Invoke(controller, [owner]);
            var after = Lookup(receipts, id, session);
            Assert.Equal("pending", after.GetProperty("state").GetString());
            var evidence = after.GetProperty("operationEvidence");
            Assert.Equal("serviceResponseRecorded", evidence.GetProperty("phase").GetString());
            Assert.Equal("0x800706BE", evidence.GetProperty("workerFailure").GetProperty("hresult").GetString());
            Assert.Equal(0xC0000005u, evidence.GetProperty("nativeExit").GetProperty("exitCode").GetUInt32());
        }
        finally
        {
            registry.Remove(owner.PipeName);
            directory.Delete();
        }
    }

    [Fact]
    public async Task OversizedSessionIdIsRejectedBeforeTracking()
    {
        using var controller = new ExcelController(launcher: new("unused.exe", []));
        var operation = Guid.NewGuid().ToString();
        var result = await controller.ProcessAsync(new ServiceRequest
        {
            Command = "session.save",
            SessionId = new string('s', 129),
            OperationId = operation
        });
        Assert.Equal("InvalidInput", result.ErrorCategory);
        using var lookup = JsonDocument.Parse((await controller.ProcessAsync(new ServiceRequest
        {
            Command = OperationReceipts.LookupCommand,
            SessionId = "target",
            Args = JsonSerializer.Serialize(new { operationId = operation })
        })).Result!);
        Assert.Equal("unknown", lookup.RootElement.GetProperty("state").GetString());
    }

    [Fact]
    public void RetentionDoesNotEvictPendingWorkAndKeepsExpiredResultsUnknown()
    {
        var clock = new ReceiptClock();
        var receipts = new OperationReceipts(clock, capacity: 1);
        var id = Guid.NewGuid();
        const string session = "target";
        Assert.Equal(OperationReceipts.Admission.Accepted,
            receipts.TryBegin(id, "table.append", session, out var operation));

        clock.Now += TimeSpan.FromHours(1);
        Assert.Equal(OperationReceipts.Admission.Full,
            receipts.TryBegin(Guid.NewGuid(), "session.save", session, out _));
        Assert.Equal("pending", Lookup(receipts, id, session).GetProperty("state").GetString());
        Assert.Equal("unknown", Lookup(receipts, id, "another-session").GetProperty("state").GetString());
        Assert.Equal(OperationReceipts.Admission.Duplicate,
            receipts.TryBegin(id, "table.append", session, out _));

        receipts.Complete(operation, new ServiceResponse
        {
            Success = false,
            ErrorCategory = "ComInterop",
            ErrorMessage = "Append failed after expansion.",
            PartialState = """{"rowsAdded":1}"""
        });
        var result = Lookup(receipts, id, session);
        Assert.Equal("failed", result.GetProperty("state").GetString());
        Assert.Equal("ComInterop", result.GetProperty("result").GetProperty("errorCategory").GetString());
        Assert.Equal(1, result.GetProperty("result").GetProperty("partialState").GetProperty("rowsAdded").GetInt32());
        clock.Now += TimeSpan.FromMinutes(15);
        Assert.Equal("unknown", Lookup(receipts, id, session).GetProperty("state").GetString());
        Assert.Equal(OperationReceipts.Admission.Accepted,
            receipts.TryBegin(Guid.NewGuid(), "session.save", session, out _));
    }

    [Theory]
    [InlineData("ServiceUnavailable", "{\"outcome\":\"unknown\"}")]
    [InlineData("ExcelProcessDied", null)]
    [InlineData("ComInterop", "{\"diagnostics\":{\"execution\":{\"complete\":true,\"callbackReturned\":true}}}")]
    public void TransportDisconnectKeepsTheOperationOutcomeUnknown(string category, string? partialState)
    {
        var receipts = new OperationReceipts();
        var id = Guid.NewGuid();
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, "session.save", "target", out var operation));
        receipts.Complete(operation, new ServiceResponse
        {
            Success = false,
            ErrorCategory = category,
            ErrorMessage = "Worker exited before replying.",
            PartialState = partialState
        });
        var result = Lookup(receipts, id, "target");
        Assert.Equal("unknown", result.GetProperty("state").GetString());
        Assert.False(result.GetProperty("result").GetProperty("success").GetBoolean());
    }

    [Fact]
    public void RecordingFailureDoesNotTurnConfirmedSaveIntoFailedWorkbookOperation()
    {
        const string session = "target";
        var receipts = new OperationReceipts();
        var id = Guid.NewGuid();
        var request = new ServiceRequest { Command = "session.save", SessionId = session };
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, request.Command, session, out var operation));
        var completed = new ServiceResponse { Success = true, Result = """{"success":true,"saved":true}""" };
        receipts.Complete(operation, completed.WithCompletionFailure(request, new IOException("Ownership record unavailable.")));

        var result = Lookup(receipts, id, session);
        Assert.Equal("completed", result.GetProperty("state").GetString());
        Assert.True(result.GetProperty("result").GetProperty("saved").GetBoolean());
        Assert.Contains("Ownership record unavailable.", result.GetProperty("recordingError").GetString(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("{}")]
    [InlineData("""{"outcome":"completed","controller":"returning"}""")]
    [InlineData("null")]
    public void SaveReceipt_EnvelopeCannotClearAnUnconfirmedWorkerOutcome(string? envelope)
    {
        var receipts = new OperationReceipts();
        var id = Guid.NewGuid();
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, "session.save", "target", out var operation));
        receipts.Complete(operation, new ServiceResponse
        {
            Success = true,
            Result = """{"saved":true,"partialState":{"outcome":"unknown","phase":"verifying","save":{"hasUnsavedChanges":null}}}""",
            PartialState = envelope
        });

        var receipt = Lookup(receipts, id, "target");
        Assert.Equal("unknown", receipt.GetProperty("state").GetString());
        var result = receipt.GetProperty("result");
        Assert.False(result.GetProperty("success").GetBoolean());
        var retained = result.GetProperty("partialState");
        Assert.Equal("unknown", retained.GetProperty("outcome").GetString());
        Assert.Equal("verifying", retained.GetProperty("phase").GetString());
        Assert.Equal(JsonValueKind.Null, retained.GetProperty("save").GetProperty("hasUnsavedChanges").ValueKind);
        if (envelope?.Contains("controller", StringComparison.Ordinal) == true)
            Assert.Equal("returning", retained.GetProperty("controller").GetString());
    }

    [Theory]
    [InlineData(true, "unknown")]
    [InlineData(false, "failed")]
    public void SaveReceipt_ControllerEvidencePreservesWorkerExecution(bool returned, string expectedState)
    {
        var receipts = new OperationReceipts();
        var id = Guid.NewGuid();
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, "session.save", "target", out var operation));
        var execution = new { complete = true, callbackReturned = returned };
        var response = new ServiceResponse
        {
            Success = false,
            SessionId = "target",
            ErrorCategory = "Busy",
            Result = JsonSerializer.Serialize(new { partialState = new { diagnostics = new { execution } } })
        };
        receipts.Complete(operation, response);
        var recorded = Lookup(receipts, id, "target");
        Assert.Equal(expectedState, recorded.GetProperty("state").GetString());

        var reply = receipts.IncludeEvidenceInFailure(operation, response).ReadCommandResult("session.save");
        Assert.False(reply.Success);
        Assert.Equal(returned, reply.CompletionUnconfirmed);
        var diagnostics = reply.PartialState!["diagnostics"]!;
        Assert.Equal("controllerAccepted", diagnostics["operationEvidence"]!["phase"]!.GetValue<string>());
        Assert.True(diagnostics["execution"]!["complete"]!.GetValue<bool>());
        Assert.Equal(returned, diagnostics["execution"]!["callbackReturned"]!.GetValue<bool>());
    }

    [Theory]
    [InlineData(false, null)]
    [InlineData(null, """{"controller":"returning"}""")]
    public void SaveReceipt_KeepsWorkerEvidenceWhenConfirmationIsMissing(bool? saved, string? envelope)
    {
        var receipts = new OperationReceipts();
        var id = Guid.NewGuid();
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, "session.save", "target", out var operation));
        var state = new { phase = "verifying", save = new { hasUnsavedChanges = true } };
        receipts.Complete(operation, new ServiceResponse
        {
            Success = true,
            Result = JsonSerializer.Serialize(new { sessionId = "target", saved, partialState = state }, ServiceProtocol.JsonOptions),
            PartialState = envelope
        });

        var receipt = Lookup(receipts, id, "target");
        Assert.Equal("unknown", receipt.GetProperty("state").GetString());
        var result = receipt.GetProperty("result");
        Assert.False(result.GetProperty("success").GetBoolean());
        var partial = result.GetProperty("partialState");
        Assert.Equal("unknown", partial.GetProperty("outcome").GetString());
        var retained = partial.GetProperty("operationPartialState");
        Assert.Equal("verifying", retained.GetProperty("phase").GetString());
        Assert.True(retained.GetProperty("save").GetProperty("hasUnsavedChanges").GetBoolean());
        if (envelope is not null)
            Assert.Equal("returning", retained.GetProperty("controller").GetString());
    }

    [Theory]
    [InlineData("session.save", null, "unknown")]
    [InlineData("session.save", """{"success":true}""", "unknown")]
    [InlineData("session.save", """{"saved":false}""", "unknown")]
    [InlineData("session.save", """{"saved":"true"}""", "unknown")]
    [InlineData("session.save", """{"saved":false,"saved":true}""", "unknown")]
    [InlineData("session.save", """{"saved":true,"sessionId":"other"}""", "unknown")]
    [InlineData("session.save", """{"saved":true,"sessionId":"target"}""", "completed")]
    [InlineData("session.save", """{"saved":true,"partialState":{"outcome":"unknown"}}""", "unknown")]
    [InlineData("session.save", """{"saved":true}""", "completed")]
    [InlineData("table.append", """{"success":true}""", "completed")]
    [InlineData("vba.invoke", """{"success":true}""", "completed")]
    public void SaveReceipt_RequiresExplicitSaveConfirmationOnlyForSave(string command, string? payload, string state)
    {
        var receipts = new OperationReceipts();
        var id = Guid.NewGuid();
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, command, "target", out var operation));
        receipts.Complete(operation, new ServiceResponse { Success = true, Result = payload });
        var receipt = Lookup(receipts, id, "target");
        Assert.Equal(state, receipt.GetProperty("state").GetString());
        var result = receipt.GetProperty("result");
        Assert.Equal(state == "completed", result.GetProperty("success").GetBoolean());
        if (state == "unknown")
        {
            Assert.Equal("InvalidResponse", result.GetProperty("errorCategory").GetString());
            Assert.Equal("unknown", result.GetProperty("partialState").GetProperty("outcome").GetString());
        }
    }

    [Theory]
    [InlineData(true, "InvalidResponse")]
    [InlineData(false, "Busy")]
    public void SaveReceipt_KeepsRequestedSessionWhenTheReplyNamesAnotherWorkbook(bool delivered, string category)
    {
        var receipts = new OperationReceipts();
        var id = Guid.NewGuid();
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, "session.save", "target", out var operation));
        receipts.Complete(operation, new ServiceResponse
        {
            Success = delivered,
            SessionId = "other",
            ErrorCategory = delivered ? null : "Busy",
            Result = delivered ? """{"saved":true}""" : null
        });
        var receipt = Lookup(receipts, id, "target");
        Assert.Equal("unknown", receipt.GetProperty("state").GetString());
        var result = receipt.GetProperty("result");
        Assert.False(result.GetProperty("success").GetBoolean());
        Assert.Equal("target", result.GetProperty("workbook_session_id").GetString());
        Assert.Equal(category, result.GetProperty("errorCategory").GetString());
        Assert.Equal("unknown", result.GetProperty("partialState").GetProperty("outcome").GetString());
    }

    [Theory]
    [InlineData(false, "Busy")]
    [InlineData(true, "Permissions")]
    public void SaveReceipt_PreservesReportedFailureWithoutSaveConfirmation(bool delivered, string category)
    {
        const string message = "The original save was refused.";
        var receipts = new OperationReceipts();
        var id = Guid.NewGuid();
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, "session.save", "target", out var operation));
        receipts.Complete(operation, new ServiceResponse
        {
            Success = delivered,
            ErrorCategory = delivered ? null : category,
            ErrorMessage = delivered ? null : message,
            Result = delivered ? JsonSerializer.Serialize(new { success = false, errorCategory = category, errorMessage = message }) : null
        });

        var receipt = Lookup(receipts, id, "target");
        Assert.Equal("failed", receipt.GetProperty("state").GetString());
        var result = receipt.GetProperty("result");
        Assert.False(result.GetProperty("success").GetBoolean());
        Assert.Equal(category, result.GetProperty("errorCategory").GetString());
        Assert.Equal(message, result.GetProperty("errorMessage").GetString());
    }

    [Theory]
    [InlineData(false, "unknown")]
    [InlineData(true, "partially-applied")]
    public async Task LateAppendFailureRetainsVerifiedExpansionAndWritePhase(bool expansionVerified, string expectedState)
    {
        const string session = "target";
        var receipts = new OperationReceipts();
        var id = Guid.NewGuid();
        using var service = new ExcelMcpService();
        var request = new ServiceRequest
        {
            Command = "table.append",
            SessionId = session,
            LateNativeCompletion = Task.FromException<OperationResult>(new TableAppendException("Append stopped.",
                new("Stock", 5, 7, expansionVerified, false), new InvalidOperationException("Native failure")))
        };
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, request.Command, session, out var operation));
        var response = await service.ResolveLateNativeResponseAsync(request);
        receipts.Complete(operation, Assert.IsType<ServiceResponse>(response));
        var result = Lookup(receipts, id, session);
        Assert.Equal(expectedState, result.GetProperty("state").GetString());
        var append = result.GetProperty("result").GetProperty("partialState").GetProperty("append");
        Assert.Equal("Stock", append.GetProperty("tableName").GetString());
        Assert.Equal(5, append.GetProperty("originalRowCount").GetInt32());
        Assert.Equal(7, append.GetProperty("expectedRowCount").GetInt32());
        Assert.Equal(expansionVerified, append.GetProperty("expansionVerified").GetBoolean());
        Assert.False(append.GetProperty("valueWriteAttempted").GetBoolean());
    }

    [Fact]
    public async Task LateVbaInvokeRetainsTheOriginalTypedResult()
    {
        const string session = "target";
        using var service = new ExcelMcpService();
        var completion = new TaskCompletionSource<VbaInvokeResult>(TaskCreationOptions.RunContinuationsAsynchronously);
        var request = new ServiceRequest
        {
            Command = "vba.invoke",
            SessionId = session,
            LateNativeCompletion = completion.Task
        };
        var receipts = new OperationReceipts();
        var id = Guid.NewGuid();
        Assert.Equal(OperationReceipts.Admission.Accepted,
            receipts.TryBegin(id, request.Command, session, out var operation));
        var response = service.ResolveLateNativeResponseAsync(request);
        Assert.False(response.IsCompleted);
        Assert.Equal("pending", Lookup(receipts, id, session).GetProperty("state").GetString());

        completion.SetResult(new VbaInvokeResult
        {
            Success = true,
            Action = "invoke",
            ReturnKind = "array",
            Values = [[false, 0], ["sample", null]]
        });
        receipts.Complete(operation, Assert.IsType<ServiceResponse>(await response));

        var receipt = Lookup(receipts, id, session);
        Assert.Equal("completed", receipt.GetProperty("state").GetString());
        Assert.Equal("vba.invoke", receipt.GetProperty("command").GetString());
        var result = receipt.GetProperty("result");
        Assert.Equal("array", result.GetProperty("returnKind").GetString());
        var values = result.GetProperty("values");
        Assert.False(values[0][0].GetBoolean());
        Assert.Equal(0, values[0][1].GetInt32());
        Assert.Equal("sample", values[1][0].GetString());
        Assert.Equal(JsonValueKind.Null, values[1][1].ValueKind);
        Assert.Equal("unknown", Lookup(receipts, id, "different-session").GetProperty("state").GetString());
        Assert.Equal(OperationReceipts.Admission.Duplicate,
            receipts.TryBegin(id, request.Command, session, out _));
    }

    [Fact]
    public async Task LateVbaDisconnectLeavesTheReceiptUnknown()
    {
        const string session = "target";
        using var service = new ExcelMcpService();
        var request = new ServiceRequest
        {
            Command = "vba.invoke",
            SessionId = session,
            LateNativeCompletion = Task.FromException<VbaInvokeResult>(
                Marshal.GetExceptionForHR(ResiliencePipelines.RPC_E_CALL_FAILED, new IntPtr(-1))!)
        };
        var receipts = new OperationReceipts();
        var id = Guid.NewGuid();
        Assert.Equal(OperationReceipts.Admission.Accepted,
            receipts.TryBegin(id, request.Command, session, out var operation));

        var response = Assert.IsType<ServiceResponse>(await service.ResolveLateNativeResponseAsync(request));
        receipts.Complete(operation, response);

        var receipt = Lookup(receipts, id, session);
        Assert.Equal("unknown", receipt.GetProperty("state").GetString());
        var result = receipt.GetProperty("result");
        Assert.False(result.GetProperty("success").GetBoolean());
        Assert.Equal("ExcelDisconnected", result.GetProperty("errorCategory").GetString());
        Assert.Equal("0x800706BE", result.GetProperty("hresult").GetString());
    }

    [Fact]
    public async Task LateVbaInvokeKeepsCompletionWhenTheReturnExceedsTheReceiptBudget()
    {
        const string session = "target";
        using var service = new ExcelMcpService();
        var value = new string('\u00E9', 5000);
        var request = new ServiceRequest
        {
            Command = "vba.invoke",
            SessionId = session,
            LateNativeCompletion = Task.FromResult(new VbaInvokeResult
            {
                Success = true,
                Action = "invoke",
                ReturnKind = "string",
                Value = value
            })
        };
        var receipts = new OperationReceipts();
        var id = Guid.NewGuid();
        Assert.Equal(OperationReceipts.Admission.Accepted,
            receipts.TryBegin(id, request.Command, session, out var operation));
        var response = Assert.IsType<ServiceResponse>(await service.ResolveLateNativeResponseAsync(request));
        using var payload = JsonDocument.Parse(response.Result!);
        Assert.Equal(value, payload.RootElement.GetProperty("value").GetString());

        receipts.Complete(operation, response);

        var receipt = Lookup(receipts, id, session);
        Assert.Equal("completed", receipt.GetProperty("state").GetString());
        Assert.False(receipt.TryGetProperty("result", out _));
        Assert.DoesNotContain(value, receipt.GetRawText(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(true, "completed")]
    [InlineData(false, "failed")]
    public async Task TrackedPatchWaitsForLateExcelReadback(bool success, string expectedState)
    {
        const string command = "range.patch-cells";
        const string session = "target";
        using var service = new ExcelMcpService();
        var completion = new TaskCompletionSource<RangePatchResult>(TaskCreationOptions.RunContinuationsAsynchronously);
        var request = new ServiceRequest { Command = command, SessionId = session, LateNativeCompletion = completion.Task };
        var id = Guid.NewGuid();
        Assert.Equal(id, OperationReceipts.ValidateTracking(command, id.ToString("D")));
        var receipts = new OperationReceipts();
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, command, session, out var operation));
        var pending = service.ResolveLateNativeResponseAsync(request);
        Assert.False(pending.IsCompleted);
        Assert.Equal("pending", Lookup(receipts, id, session).GetProperty("state").GetString());
        var patch = new RangePatchResult { Success = success, SheetName = "Orders" };
        if (success)
            patch.ConfirmedAddresses.Add("B2");
        else
        {
            patch.ConflictAddresses.Add("B2");
            patch.ErrorCategory = "Conflict";
            patch.ErrorMessage = "Unexpected value";
        }
        completion.SetResult(patch);
        receipts.Complete(operation, Assert.IsType<ServiceResponse>(await pending));
        var receipt = Lookup(receipts, id, session);
        Assert.Equal(expectedState, receipt.GetProperty("state").GetString());
        Assert.Equal(command, receipt.GetProperty("command").GetString());
        var result = receipt.GetProperty("result");
        Assert.Equal(success, result.GetProperty("success").GetBoolean());
        if (success)
            Assert.Equal("B2", result.GetProperty("confirmedAddresses")[0].GetString());
        else
            Assert.Equal("Conflict", result.GetProperty("errorCategory").GetString());
        Assert.Equal(OperationReceipts.Admission.Duplicate, receipts.TryBegin(id, command, session, out _));
    }

    [Fact]
    public void OriginalControllerPreventsAttributingAnotherControllersReceiptToTheSameRequest()
    {
        var current = Guid.NewGuid();
        var receipts = new OperationReceipts(controllerId: current);
        var id = Guid.NewGuid();
        var session = Guid.NewGuid().ToString("N");
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, "session.save", session, out _));
        JsonElement Read(string originalControllerId)
        {
            var args = JsonSerializer.Serialize(new { operationId = id, originalControllerId });
            ExcelMcpService.ValidateSessionActionArguments("operation-result", args);
            using var json = JsonDocument.Parse(receipts.Lookup(args, session).Result!);
            return json.RootElement.Clone();
        }
        Assert.Equal("pending", Read(current.ToString("D")).GetProperty("state").GetString());
        var different = Read(Guid.NewGuid().ToString("D"));
        Assert.Equal("unknown", different.GetProperty("state").GetString());
        Assert.Equal("disabled", different.GetProperty("historicalEvidence").GetProperty("status").GetString());
        Assert.False(different.TryGetProperty("command", out _));
        Assert.Throws<ArgumentException>(() => Read("invalid"));
    }

    private static JsonElement Lookup(OperationReceipts receipts, Guid id, string sessionId)
    {
        var response = receipts.Lookup(JsonSerializer.Serialize(new { operationId = id }), sessionId);
        using var json = JsonDocument.Parse(response.Result!);
        return json.RootElement.Clone();
    }

    private sealed class ReceiptClock : TimeProvider
    {
        internal DateTimeOffset Now { get; set; } = DateTimeOffset.UnixEpoch;
        public override DateTimeOffset GetUtcNow() => Now;
    }
}
