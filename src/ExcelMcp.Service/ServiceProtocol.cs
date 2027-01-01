using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.Json.Serialization;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Generated;

// Re-export shared types from ComInterop for CLI internal use
using SharedProtocol = Sbroenne.ExcelMcp.ComInterop.ServiceClient.ServiceProtocol;
using SharedResponse = Sbroenne.ExcelMcp.ComInterop.ServiceClient.ServiceResponse;

namespace Sbroenne.ExcelMcp.Service;

/// <summary>
/// Protocol messages for CLI-to-service communication over named pipes.
/// Pattern: CLI sends JSON request → Service executes → Returns JSON response.
/// All messages are newline-delimited JSON.
///
/// NOTE: This is a thin wrapper over the shared ComInterop.ServiceClient types
/// for backward compatibility within CLI.
/// </summary>
public static class ServiceProtocol
{
    public static readonly JsonSerializerOptions JsonOptions = SharedProtocol.JsonOptions;
    internal static readonly JsonDocumentOptions BatchResponseDocumentOptions = new() { AllowDuplicateProperties = false };

    public static string Serialize<T>(T message) => SharedProtocol.Serialize(message);
    public static T? Deserialize<T>(string json) => SharedProtocol.Deserialize<T>(json);
}

/// <summary>
/// Request sent from CLI to service.
/// </summary>
public sealed class ServiceRequest
{
    /// <summary>Command to execute (e.g., "session.open", "sheet.list", "range.get-values").</summary>
    public required string Command { get; init; }

    /// <summary>Session ID for commands that operate on a session.</summary>
    public string? SessionId { get; init; }

    /// <summary>JSON-serialized command arguments.</summary>
    public string? Args { get; init; }

    /// <summary>Source of the request.</summary>
    public string? Source { get; init; }

    /// <summary>Optional caller-selected receipt ID for a supported workbook command.</summary>
    public string? OperationId { get; init; }

    internal static bool RequestsCloseSave(string command, string? args) =>
        command == "session.close" && ServiceRegistry.DeserializeArgs<SessionCloseArgs>(args)?.Save == true;

    // Bound by the tray and carried on the private worker call, never a public command argument.
    internal SessionDescriptor? ExpectedCloseTarget { get; set; }
    internal static ServiceRequest CloseFromTray(SessionDescriptor selected, bool save) => new()
    {
        Command = "session.close",
        SessionId = selected.SessionId,
        Args = JsonSerializer.Serialize(new { save }),
        ExpectedCloseTarget = selected
    };

    // Host-only cancellation of this request's unstarted Excel work; never serialized.
    internal CancellationToken CallerCancellation { get; set; }
    internal Task? LateNativeCompletion { get; set; }
    internal Task<ServiceResponse?>? LateWorkerResponse { get; set; }
}

/// <summary>
/// Response sent from service to CLI.
/// </summary>
public sealed class ServiceResponse
{
    /// <summary>Whether the command succeeded.</summary>
    public bool Success { get; init; }

    /// <summary>The service command that produced this response, when available.</summary>
    public string? Command { get; init; }

    /// <summary>The session ID associated with this response, when available.</summary>
    public string? SessionId { get; init; }

    /// <summary>Error message if Success is false.</summary>
    public string? ErrorMessage { get; init; }

    /// <summary>Structured error category if Success is false.</summary>
    public string? ErrorCategory { get; init; }

    /// <summary>Exception type that produced the failure, when available.</summary>
    public string? ExceptionType { get; init; }

    /// <summary>HRESULT from a COM failure, when available.</summary>
    [JsonPropertyName("hresult")]
    public string? HResult { get; init; }

    /// <summary>Inner exception details, when available.</summary>
    public string? InnerError { get; init; }

    /// <summary>JSON-serialized workbook changes retained after an operation failed.</summary>
    public string? PartialState { get; init; }

    /// <summary>JSON-serialized result data.</summary>
    public string? Result { get; init; }

    private const string UnconfirmedSave = "Excel did not confirm the save. Inspect the workbook before continuing.";
    private const string UnconfirmedClose = "Excel did not confirm the requested close or save. Inspect session status and the saved workbook before continuing.";
    private const string InvalidStartup = "Workbook startup returned no valid session ID. Inspect session status before continuing.";

    private static bool StartsSession(string command) => command is "session.open" or "session.create" or "session.attach";

    // A later close with save=false would discard edits even if a save was
    // refused before dispatch and therefore returned no partial state.
    internal static bool StopBatchAfterFailure(string canonicalCommand, JsonElement? args, ResultJson? result = null) =>
        canonicalCommand is "session.save" or "workbook.save-as" or "workbook.save-copy-as" ||
        (canonicalCommand == "session.close" && args is { ValueKind: JsonValueKind.Object } close &&
            close.TryGetProperty("save", out var save) && save.ValueKind == JsonValueKind.True) ||
        (result is { MustStopBatch: true } && canonicalCommand is not ("service.status" or "service.ping"));

    // Both adapters use the dispatched command and the validated result to update the batch default.
    internal static string? NextBatchSession(string canonicalCommand, ResultJson outcome, string? activeSession, string? targetSession)
    {
        if (!outcome.Success)
            return activeSession;
        if (activeSession is null && StartsSession(canonicalCommand))
            return outcome.Data?["sessionId"]?.GetValue<string>();
        if (canonicalCommand == "session.close" && string.Equals(targetSession, activeSession, StringComparison.OrdinalIgnoreCase))
            return null;
        return activeSession;
    }

    private ResultJson ReadPayload(string command, JsonDocumentOptions options, string? requestSessionId = null, bool closeWithSave = false)
    {
        var partialState = PartialState;
        // A successful service shutdown can carry a legacy plain-text warning.
        if (Success && command == "service.shutdown" && partialState is not null)
            partialState = JsonSerializer.Serialize(new { shutdownWarning = partialState }, ServiceProtocol.JsonOptions);

        if (StartsSession(command) || command is "session.save" or "session.close")
            options.AllowDuplicateProperties = false;
        var result = ResultJson.Read(Result, command, options, Success, ErrorMessage, ErrorCategory,
            SessionId, ExceptionType, HResult, InnerError, partialState, ServiceRegistry.GetResultContract(command));

        if (StartsSession(command) && result.Success)
        {
            // Startup selects a new workbook, independently of any previous session.
            if (result.Data is not JsonObject startup || !startup.ContainsKey("sessionId") ||
                !MatchesSession(startup, requestSessionId: null))
                throw new JsonException(InvalidStartup);
            if (result.CompletionUnconfirmed)
                return Unconfirmed("Workbook startup was not confirmed. Inspect session status before continuing.",
                    startup["sessionId"]!.GetValue<string>());
        }
        else if (command is "session.save" or "session.close")
        {
            var unconfirmed = command == "session.close" ? UnconfirmedClose : UnconfirmedSave;
            // Error normalization prefers the envelope ID over an ID in the payload.
            // A refusal from a different workbook does not settle a save or close.
            var data = !result.Success && Result is not null
                ? JsonNode.Parse(Result, documentOptions: options) as JsonObject
                : result.Data as JsonObject;
            if (!MatchesSession(data, requestSessionId))
                throw new JsonException(unconfirmed);
            if (result.Success && result.CompletionUnconfirmed)
                return Unconfirmed(unconfirmed, requestSessionId ?? SessionId);
            if (result.Success && (command == "session.save" || closeWithSave) &&
                (data?["saved"] is not JsonValue field || !field.TryGetValue<bool>(out var saved) || !saved))
                return ReadMalformedResult(command, requestSessionId, new JsonException(unconfirmed),
                    unconfirmed, readOnly: false, result.PartialState, command == "session.close" ? result : null);
        }
        return result;

        // A contradictory success with a verified identity still carries useful worker diagnostics.
        ResultJson Unconfirmed(string message, string? sessionId) =>
            ResultJson.Read(null, command, options, delivered: false, category: "InvalidResponse",
                message: message, sessionId: sessionId, partialState: result.PartialState?.ToJsonString());
    }

    private bool MatchesSession(JsonObject? data, string? requestSessionId)
    {
        if (SessionId is not null && requestSessionId is not null && SessionId != requestSessionId)
            return false;
        var expected = requestSessionId ?? SessionId;
        return data is null || Matches("sessionId") && Matches("workbook_session_id");

        bool Matches(string property)
        {
            if (!data.TryGetPropertyValue(property, out var id))
                return true;
            if (id is not JsonValue value || !value.TryGetValue<string>(out var target) || string.IsNullOrWhiteSpace(target))
                return false;
            expected ??= target;
            return target == expected;
        }
    }

    internal ResultJson ReadCommandResult(ServiceRequest request, JsonDocumentOptions documentOptions = default) =>
        ReadCommandResult(request.Command, documentOptions, request.SessionId,
            Success && ServiceRequest.RequestsCloseSave(request.Command, request.Args));

    internal ResultJson ReadCommandResult(string command, JsonDocumentOptions documentOptions = default, string? requestSessionId = null,
        bool closeWithSave = false)
    {
        if (command == "service.status")
            return ReadServiceStatus(out _);
        try
        {
            return ReadPayload(command, documentOptions, requestSessionId, closeWithSave);
        }
        catch (JsonException ex) when (command is "session.save" or "session.close" || StartsSession(command))
        {
            var message = command switch
            {
                "session.save" => UnconfirmedSave,
                "session.close" => UnconfirmedClose,
                _ => InvalidStartup
            };
            return ReadMalformedResult(command, StartsSession(command) ? null : requestSessionId, ex, message, readOnly: false);
        }
    }

    internal ResultJson ReadServiceStatus(out ServiceStatus? status)
    {
        const string command = "service.status";
        const string message = "Service returned an invalid status response.";
        status = null;
        try
        {
            var result = ReadPayload(command, ServiceProtocol.BatchResponseDocumentOptions);
            if (!result.Success)
                return result;

            // An empty object deserializes as a stopped service with zero sessions.
            // Only a live controller can issue a successful status reply.
            var observed = result.Data is JsonObject data && data["sessionCount"] is not null
                ? data.Deserialize<ServiceStatus>(ServiceProtocol.JsonOptions)
                : null;
            if (observed is { Running: true, ProcessId: > 0, SessionCount: >= 0 } && observed.StartTime != default)
            {
                status = observed;
                return result;
            }
        }
        catch (JsonException ex)
        {
            return ReadMalformedResult(command, null, ex, message, readOnly: true);
        }
        return ReadMalformedResult(command, null, new JsonException(message), message, readOnly: true);
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "The fallback preserves the original service error or reports an invalid reply explicitly. Only malformed optional state is omitted.")]
    internal ResultJson ReadMalformedResult(
        string command, string? requestSessionId, Exception parseError, string invalidResponseMessage, bool readOnly,
        JsonNode? verifiedState = null, ResultJson? verifiedClose = null)
    {
        JsonElement? retainedState = null;
        if ((verifiedState?.ToJsonString() ?? PartialState) is { } state)
        {
            try
            {
                using var document = JsonDocument.Parse(state, ServiceProtocol.BatchResponseDocumentOptions);
                retainedState = document.RootElement.Clone();
            }
            catch (JsonException)
            {
                // Never return malformed state or replace a known service failure.
                retainedState = null;
            }
        }

        var partialState = readOnly
            ? retainedState?.GetRawText()
            : JsonSerializer.Serialize(new
            {
                outcome = "unknown",
                message = "Command completion could not be confirmed after an invalid reply. Inspect the affected session before continuing.",
                operationPartialState = retainedState
            }, ServiceProtocol.JsonOptions);
        // A matched close reply can explain why no save occurred. Keep its diagnostics
        // without forwarding any unconfirmed saved flag or other outcome fields.
        JsonObject? diagnostics = null;
        if (verifiedClose is not null)
        {
            diagnostics = [];
            if (verifiedClose.Warnings is { } warnings)
                diagnostics["warnings"] = warnings.DeepClone();
            if (verifiedClose.Data is JsonObject close)
                foreach (var key in new[] { "message", "closeTimingsMs" })
                    if (close[key] is { } value)
                        diagnostics[key] = value.DeepClone();
        }
        return ResultJson.Read(diagnostics?.ToJsonString(), command, delivered: false,
            message: (!Success ? ErrorMessage : null) ?? invalidResponseMessage,
            category: (!Success ? ErrorCategory : null) ?? "InvalidResponse",
            sessionId: command is "session.save" or "session.close" ? requestSessionId ?? SessionId : SessionId ?? requestSessionId,
            exceptionType: ExceptionType ?? parseError.GetType().Name,
            hresult: HResult, innerError: InnerError, partialState: partialState);
    }

    internal ServiceResponse WithCompletionFailure(ServiceRequest request, Exception error)
    {
        bool completionUnconfirmed;
        JsonObject? save = null;
        bool? targetSaveConfirmed = null;
        string? result = Result;
        try
        {
            var outcome = ReadPayload(request.Command, default, request.SessionId,
                Success && ServiceRequest.RequestsCloseSave(request.Command, request.Args));
            completionUnconfirmed = outcome.CompletionUnconfirmed;
            // Keep the batch stop signal visible even if both worker and controller fail to record the reply.
            var state = outcome.PartialState as JsonObject;
            save = state?["save"] as JsonObject;
            if (state?["targetSaveConfirmed"]?.GetValueKind() == JsonValueKind.True)
                targetSaveConfirmed = true;
        }
        catch (JsonException)
        {
            // Invalid response JSON leaves completion unconfirmed. Keep it only in the original reply.
            completionUnconfirmed = true;
            result = null;
        }
        catch (ArgumentException)
        {
            // A JSON object with duplicate keys can fail when its fields are accessed.
            completionUnconfirmed = true;
            result = null;
        }

        return new ServiceResponse
        {
            Success = false,
            Command = request.Command,
            SessionId = ExcelController.SelectsWorkbookWithoutSession(request.Command)
                ? SessionId : request.SessionId ?? SessionId,
            ErrorCategory = "ServiceUnavailable",
            ExceptionType = error.GetType().Name,
            ErrorMessage = $"{error.GetType().Name}: {error.Message}",
            InnerError = ErrorMessage,
            Result = result,
            PartialState = JsonSerializer.Serialize(new
            {
                outcome = completionUnconfirmed ? "unknown" : "completed",
                save,
                targetSaveConfirmed,
                response = this,
                message = completionUnconfirmed
                    ? "Workbook completion could not be confirmed, and recording the response failed. Inspect the affected session before continuing."
                    : "The workbook request finished, but recording its completion failed. Do not repeat workbook changes."
            }, ServiceProtocol.JsonOptions)
        };
    }

    // The worker and controller can each fail to record the preceding reply. Keep the
    // original operation separate from both recording failures and retain any uncertainty.
    internal (ServiceResponse Response, bool Unknown) ReadCompletion(Action<ServiceResponse>? onFailure = null)
    {
        var response = this;
        bool unknown = false;
        for (var depth = 0; depth < 2 && response.ReadCompletionFailure() is { } retained; depth++)
        {
            onFailure?.Invoke(response);
            unknown |= !retained.CompletionKnown;
            response = retained.Response;
        }
        return (response, unknown);
    }

    internal (ServiceResponse Response, bool CompletionKnown)? ReadCompletionFailure()
    {
        if (ErrorCategory != "ServiceUnavailable" || PartialState is not { } state)
            return null;

        try
        {
            using var document = JsonDocument.Parse(state);
            var root = document.RootElement;
            if (root.ValueKind != JsonValueKind.Object
                || !root.TryGetProperty("outcome", out var outcome) || outcome.ValueKind != JsonValueKind.String
                || outcome.GetString() is not ("completed" or "unknown")
                || !root.TryGetProperty("response", out var original) || original.ValueKind != JsonValueKind.Object)
                return null;

            return original.Deserialize<ServiceResponse>(ServiceProtocol.JsonOptions) is { } parsed
                ? (parsed, outcome.GetString() == "completed") : null;
        }
        catch (JsonException)
        {
            return null;
        }
    }

    internal ServiceResponse WithPartialState(string partialState) => new()
    {
        Success = Success,
        Command = Command,
        SessionId = SessionId,
        ErrorCategory = ErrorCategory,
        ErrorMessage = ErrorMessage,
        ExceptionType = ExceptionType,
        HResult = HResult,
        InnerError = InnerError,
        Result = Result,
        PartialState = partialState
    };

    internal ServiceResponse WithCloseTimings(IReadOnlyDictionary<string, double> timings) =>
        WithResultTimings("closeTimingsMs", timings);

    internal ServiceResponse WithResultTimings(string property, IReadOnlyDictionary<string, double> timings)
    {
        var result = Result is null ? new JsonObject() : JsonNode.Parse(Result)!.AsObject();
        if (result[property] is not JsonObject measured)
        {
            measured = new JsonObject();
            result[property] = measured;
        }
        foreach (var (stage, elapsedMs) in timings)
            measured[stage] = elapsedMs;
        return new ServiceResponse
        {
            Success = Success,
            Command = Command,
            SessionId = SessionId,
            ErrorMessage = ErrorMessage,
            ErrorCategory = ErrorCategory,
            ExceptionType = ExceptionType,
            HResult = HResult,
            InnerError = InnerError,
            PartialState = PartialState,
            Result = result.ToJsonString(ServiceProtocol.JsonOptions)
        };
    }

    /// <summary>
    /// Creates from shared response type.
    /// </summary>
    public static ServiceResponse FromShared(SharedResponse shared) => new()
    {
        Success = shared.Success,
        Command = shared.Command,
        SessionId = shared.SessionId,
        ErrorMessage = shared.ErrorMessage,
        ErrorCategory = shared.ErrorCategory,
        ExceptionType = shared.ExceptionType,
        HResult = shared.HResult,
        InnerError = shared.InnerError,
        PartialState = shared.PartialState,
        Result = shared.Result
    };
}

/// <summary>
/// Service status information.
/// </summary>
public sealed class ServiceStatus
{
    public bool Running { get; init; }
    public int ProcessId { get; init; }
    public int SessionCount { get; init; }
    public DateTime StartTime { get; init; }
    public TimeSpan Uptime => Running ? DateTime.UtcNow - StartTime : TimeSpan.Zero;
}
