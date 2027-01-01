using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.Json.Serialization;

namespace Sbroenne.ExcelMcp.Core.Models;

/// <summary>Marks nested operation results whose failures make the enclosing operation fail.</summary>
[AttributeUsage(AttributeTargets.Property)]
public sealed class ResultOutcomeAttribute : Attribute;

/// <summary>Outcome information generated from an operation's source return type.</summary>
public sealed record ResultContract(
    bool ReadOnly,
    string[] OutcomePaths);

/// <summary>One interpreted operation outcome, independent of its delivery protocol.</summary>
public sealed class ResultJson
{
    /// <summary>Whether the operation succeeded, rather than merely being delivered.</summary>
    public bool Success { get; private set; }

    /// <summary>Business data, with root outcome metadata removed.</summary>
    public JsonNode? Data { get; private set; }
    private bool HasData { get; set; }

    /// <summary>Warnings reported by the operation.</summary>
    public JsonNode? Warnings { get; private set; }

    /// <summary>Structured failure information.</summary>
    public JsonObject? Error { get; private set; }

    /// <summary>Exact retained state reported by the execution owner.</summary>
    public JsonNode? PartialState { get; private set; }

    /// <summary>Whether a failed response leaves the original Excel operation's outcome unconfirmed.</summary>
    public bool CompletionUnconfirmed =>
        Error?["category"]?.GetValue<string>() is "Timeout" or "Cancelled" or "ExcelDisconnected" or "ExcelProcessDied" ||
        ReadString(PartialState as JsonObject, "outcome") == "unknown" ||
        !Success && PartialState is JsonObject state && CallbackReturned(state["diagnostics"]);

    /// <summary>A failed save can leave changes in memory even if Excel acknowledged writing the file.</summary>
    public bool MustStopBatch => CompletionUnconfirmed || !Success && PartialState is JsonObject state &&
        (state["save"] is JsonObject ||
         state["targetSaveConfirmed"] is JsonValue confirmed && confirmed.TryGetValue<bool>(out var saved) && saved);

    private static bool CallbackReturned(JsonNode? diagnostics) =>
        diagnostics is JsonObject details && details["execution"] is JsonObject execution &&
        execution["complete"] is JsonValue complete && complete.TryGetValue<bool>(out var exact) && exact &&
        execution["callbackReturned"] is JsonValue returned && returned.TryGetValue<bool>(out var completed) && completed;

    /// <summary>Serialization preserves false, zero, and null business values.</summary>
    public static JsonSerializerOptions Options { get; } = new(JsonSerializerDefaults.Web)
    {
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

    /// <summary>Reads an operation result without losing an inner negative outcome.</summary>
    public static ResultJson Read(
        string? json,
        string command,
        bool delivered = true,
        string? message = null,
        string? category = null,
        string? sessionId = null,
        string? exceptionType = null,
        string? hresult = null,
        string? innerError = null,
        string? partialState = null,
        ResultContract? contract = null) =>
        Read(json, command, default(JsonDocumentOptions), delivered, message, category, sessionId,
            exceptionType, hresult, innerError, partialState, contract);

    /// <summary>Reads an operation result and its partial state with the supplied JSON parsing options.</summary>
    public static ResultJson Read(
        string? json,
        string command,
        JsonDocumentOptions documentOptions,
        bool delivered = true,
        string? message = null,
        string? category = null,
        string? sessionId = null,
        string? exceptionType = null,
        string? hresult = null,
        string? innerError = null,
        string? partialState = null,
        ResultContract? contract = null)
    {
        bool fileTest = command.Equals("session.test", StringComparison.OrdinalIgnoreCase);
        bool inventory = command.Equals("session.list", StringComparison.OrdinalIgnoreCase);
        if ((fileTest || inventory || contract is { ReadOnly: true }) && string.IsNullOrWhiteSpace(json))
            json = null;
        JsonNode? data;
        try
        {
            var resultOptions = documentOptions;
            if (fileTest || inventory)
                resultOptions.AllowDuplicateProperties = false;
            data = json is null ? null : JsonNode.Parse(json, documentOptions: resultOptions);
        }
        catch (JsonException) when (fileTest || inventory)
        {
            data = null;
        }
        var root = data as JsonObject;
        bool openable = false;
        bool hasOpenable = fileTest && root?["canOpen"] is JsonValue canOpen &&
            canOpen.TryGetValue(out openable);
        bool negative = IsNegative(root);
        bool malformedFileTest = fileTest && delivered && !negative && !hasOpenable;
        bool malformedInventory = inventory && delivered && !negative && !IsSessionInventory(root);
        bool missingReadResult = !fileTest && delivered && contract is { ReadOnly: true } && data is null;
        string? invalidResponse = malformedFileTest
            ? "Excel file validation returned an invalid result. Expected one boolean canOpen field."
            : malformedInventory ? "Service returned an invalid session list. Check the original controller before continuing."
            : missingReadResult ? $"Read operation '{command}' returned no result." : null;
        var failed = !delivered || negative || (fileTest && !openable) || invalidResponse is not null;
        JsonObject? nestedFailure = null;
        if (contract is not null)
        {
            foreach (var path in contract.OutcomePaths)
            {
                nestedFailure ??= EnumerateAt(data, path.Split('.')).OfType<JsonObject>().FirstOrDefault(IsNegative);
                failed |= nestedFailure is not null;
            }
        }

        var result = new ResultJson
        {
            Success = !failed,
            Data = malformedInventory ? null : data,
            HasData = json is not null && !missingReadResult && !malformedInventory,
            Warnings = ReadWarnings(root),
            PartialState = ReadPartialState(root?["partialState"], partialState, documentOptions)
        };
        if (failed)
        {
            result.Error = new JsonObject
            {
                ["category"] = invalidResponse is not null ? "InvalidResponse" : category ??
                    ReadString(root, "errorCategory") ?? ReadString(nestedFailure, "errorCategory") ?? "OperationFailed",
                ["message"] = invalidResponse ?? message ?? ReadString(root, "errorMessage") ??
                    ReadString(nestedFailure, "errorMessage") ?? ReadString(root, "message") ?? "The operation reported a failure.",
                ["command"] = command
            };
            Add(result.Error, "sessionId", sessionId ?? ReadString(root, "sessionId") ?? ReadString(root, "workbook_session_id"));
            Add(result.Error, "exceptionType", exceptionType ?? ReadString(root, "exceptionType") ?? ReadString(nestedFailure, "exceptionType"));
            Add(result.Error, "hresult", hresult ?? ReadString(root, "hresult") ?? ReadString(nestedFailure, "hresult"));
            Add(result.Error, "innerError", innerError ?? ReadString(root, "innerError") ?? ReadString(nestedFailure, "innerError"));
        }

        if (root is not null)
        {
            foreach (var key in new[] { "success", "isError", "errorMessage", "errorCategory",
                "exceptionType", "hresult", "innerError", "warnings", "warning", "partialState" })
                root.Remove(key);
            if (ReadString(root, "command") == command)
                root.Remove("command");
            if (failed)
            {
                root.Remove("sessionId");
                root.Remove("workbook_session_id");
            }
            if (delivered && !failed && !command.StartsWith("session.", StringComparison.Ordinal) &&
                !command.Equals("chart.export-image", StringComparison.OrdinalIgnoreCase))
                root.Remove("filePath");
            if (root["action"] is JsonValue action &&
                action.TryGetValue<string>(out var actionName) &&
                command.EndsWith("." + actionName, StringComparison.Ordinal))
                root.Remove("action");
            if (root.Count == 0)
            {
                result.Data = null;
                result.HasData = false;
            }
            if (!failed && command.Equals("powerquery.list", StringComparison.OrdinalIgnoreCase) &&
                root["queries"] is JsonArray queries)
                foreach (var query in queries.OfType<JsonObject>())
                    query.Remove("formulaPreview");
        }
        return result;
    }

    /// <summary>Adds a later failure without changing the completed operation's data shape.</summary>
    public ResultJson WithFailure(string command, Exception exception, string category, string message,
        string? partialState = null)
    {
        var failure = Read(null, command, delivered: false, message: message, category: category,
            exceptionType: exception.GetType().Name, hresult: $"0x{exception.HResult:X8}",
            innerError: exception.InnerException?.Message, partialState: partialState);
        failure.Data = Data?.DeepClone();
        failure.HasData = HasData;
        failure.Warnings = Warnings?.DeepClone();
        failure.PartialState ??= PartialState?.DeepClone();
        return failure;
    }

    /// <summary>Returns the business payload in MCP's existing object form.</summary>
    public string ToToolJson() => ToToolObject().ToJsonString(Options);

    /// <summary>Creates a detached MCP response object that callers can extend.</summary>
    public JsonObject ToToolObject()
    {
        var root = Data is JsonObject data
            ? (JsonObject)data.DeepClone()
            : HasData ? new JsonObject { ["result"] = Data?.DeepClone() } : new JsonObject();
        root["success"] = Success;
        if (Warnings is not null)
            root["warnings"] = Warnings.DeepClone();
        if (PartialState is not null)
            root["partialState"] = PartialState.DeepClone();
        if (Error is not null)
        {
            root["errorMessage"] = Error["message"]?.DeepClone();
            root["errorCategory"] = Error["category"]?.DeepClone();
            foreach (var property in Error.Where(property => property.Key is not ("category" or "message")))
                root[property.Key == "sessionId" ? "workbook_session_id" : property.Key] = property.Value?.DeepClone();
        }
        return root;
    }

    /// <summary>Returns the common CLI outer object; batch items add only their index.</summary>
    public string ToCliJson(string command, long durationMs, int? index = null)
    {
        var root = new JsonObject
        {
            ["command"] = command,
            ["success"] = Success,
            ["durationMs"] = durationMs
        };
        if (index.HasValue)
            root["index"] = index.Value;
        if (HasData)
            root["data"] = Data?.DeepClone();
        if (Warnings is not null)
            root["warnings"] = Warnings.DeepClone();
        if (Error is not null)
        {
            var error = (JsonObject)Error.DeepClone();
            error.Remove("command");
            root["error"] = error;
        }
        if (PartialState is not null)
            root["partialState"] = PartialState.DeepClone();
        return root.ToJsonString(Options);
    }

    private static IEnumerable<JsonNode?> EnumerateAt(JsonNode? node, string[] path, int offset = 0)
    {
        if (node is JsonArray array)
        {
            foreach (var item in array)
                foreach (var value in EnumerateAt(item, path, offset))
                    yield return value;
        }
        else if (offset == path.Length)
            yield return node;
        else if (node is JsonObject obj && obj.TryGetPropertyValue(path[offset], out var child))
            foreach (var value in EnumerateAt(child, path, offset + 1))
                yield return value;
    }

    private static bool IsSessionInventory(JsonObject? root)
    {
        if (root?["sessions"] is not JsonArray sessions)
            return false;
        // Older endpoints may omit these fields. Supplied metadata must agree with the inventory.
        if (root.TryGetPropertyValue("success", out var success) && success?.GetValueKind() != JsonValueKind.True ||
            root.TryGetPropertyValue("isError", out var error) && error?.GetValueKind() != JsonValueKind.False)
            return false;
        if (root.TryGetPropertyValue("count", out var count) &&
            (count is not JsonValue value || !value.TryGetValue<int>(out var n) || n != sessions.Count))
            return false;
        if (root.TryGetPropertyValue("complete", out var complete) && complete?.GetValueKind() != JsonValueKind.True)
            return false;
        var ids = new HashSet<string>(StringComparer.Ordinal);
        foreach (var item in sessions)
        {
            if (item is not JsonObject session)
                return false;
            var id = ReadString(session, "sessionId");
            if (string.IsNullOrWhiteSpace(id) || !ids.Add(id) ||
                session.ContainsKey("workbook_session_id") && ReadString(session, "workbook_session_id") != id)
                return false;
        }
        return true;
    }

    private static bool IsNegative(JsonObject? root) =>
        root?["success"] is JsonValue success && success.TryGetValue<bool>(out var ok) && !ok ||
        root?["isError"] is JsonValue error && error.TryGetValue<bool>(out var failed) && failed;

    private static string? ReadString(JsonObject? root, string name) =>
        root?[name] is JsonValue value && value.TryGetValue<string>(out var text) ? text : null;

    private static JsonNode? ReadPartialState(JsonNode? inline, string? envelope, JsonDocumentOptions options)
    {
        if (envelope is null)
            return inline?.DeepClone();

        var state = JsonNode.Parse(envelope, documentOptions: options);
        // Keep the controller's diagnostics, but never let them erase an unconfirmed worker outcome.
        if (inline is not JsonObject detail)
            return state;
        var unknown = ReadString(detail, "outcome") == "unknown";
        if (state is not JsonObject controller)
            return unknown || state is null || CallbackReturned(detail["diagnostics"]) ? detail.DeepClone() : state;
        if (unknown)
            controller["outcome"] = "unknown";
        if (detail["diagnostics"] is JsonObject workerDiagnostics)
        {
            if (controller["diagnostics"] is JsonObject controllerDiagnostics)
            {
                // Add controller evidence alongside worker execution. Never combine flags from two executions.
                if (CallbackReturned(workerDiagnostics) && !CallbackReturned(controllerDiagnostics))
                    controllerDiagnostics["execution"] = workerDiagnostics["execution"]!.DeepClone();
                CopyMissing(workerDiagnostics, controllerDiagnostics);
            }
            else if (CallbackReturned(workerDiagnostics))
                controller["diagnostics"] = workerDiagnostics.DeepClone();
        }
        CopyMissing(detail, controller);
        return controller;

        static void CopyMissing(JsonObject source, JsonObject destination)
        {
            foreach (var (key, value) in source)
                if (!destination.ContainsKey(key))
                    destination[key] = value?.DeepClone();
        }
    }

    private static JsonArray? ReadWarnings(JsonObject? root)
    {
        var warnings = root?["warnings"] switch
        {
            JsonArray array => (JsonArray)array.DeepClone(),
            { } warning => new JsonArray(warning.DeepClone()),
            _ => null
        };
        if (root?["warning"] is { } singular)
        {
            warnings ??= [];
            warnings.Add(singular.DeepClone());
        }
        return warnings;
    }

    private static void Add(JsonObject root, string name, string? value)
    {
        if (value is not null)
            root[name] = value;
    }
}
