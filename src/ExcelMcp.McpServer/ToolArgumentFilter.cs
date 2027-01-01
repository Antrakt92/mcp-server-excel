using System.Text.Json;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using Sbroenne.ExcelMcp.McpServer.Tools;

namespace Sbroenne.ExcelMcp.McpServer;

internal static class ToolArgumentFilter
{
    internal static McpRequestHandler<CallToolRequestParams, CallToolResult> Wrap(
        McpRequestHandler<CallToolRequestParams, CallToolResult> next) =>
        (request, cancellationToken) =>
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (request.MatchedPrimitive is not McpServerTool tool)
                return next(request, cancellationToken);

            try
            {
                var arguments = request.Params?.Arguments
                    ?? throw new ArgumentException("The action argument is required.");
                var properties = tool.ProtocolTool.InputSchema.GetProperty("properties");
                if (!arguments.TryGetValue("action", out var action) || action.ValueKind != JsonValueKind.String)
                    throw new ArgumentException("The action argument must be a string naming an available action.");
                var canonicalAction = properties.GetProperty("action").GetProperty("enum").EnumerateArray()
                    .Select(value => value.GetString()!)
                    .FirstOrDefault(value => string.Equals(value, action.GetString(), StringComparison.OrdinalIgnoreCase))
                    ?? throw new ArgumentException("Unknown action. Use an action from this tool's schema.");

                foreach (var (name, value) in arguments)
                {
                    if (!properties.TryGetProperty(name, out var schema))
                        throw new ArgumentException($"Unknown parameter '{name}'.");
                    ValidateValueKind(name, value, schema);
                    if (name == "workbook_session_id" && value.ValueKind == JsonValueKind.String
                        && string.IsNullOrWhiteSpace(value.GetString()))
                        throw new ArgumentException("workbook_session_id must be a non-empty string.");
                }

                foreach (var required in tool.ProtocolTool.InputSchema.GetProperty("required").EnumerateArray())
                {
                    var name = required.GetString()!;
                    if (!arguments.ContainsKey(name))
                        throw new ArgumentException($"Parameter '{name}' is required.");
                }

                // Clients may send every advertised default, so only meaningful values must apply to the action.
                McpActionContract.ValidateParameters(tool.ProtocolTool.Name, canonicalAction, arguments
                    .Where(argument => !IsAdvertisedDefault(argument.Value, properties.GetProperty(argument.Key)))
                    .Select(argument => argument.Key));
                foreach (var parameter in McpActionContract.GetParameters(tool.ProtocolTool.Name, canonicalAction)
                    .Where(parameter => parameter.Required))
                {
                    if (arguments.TryGetValue(parameter.Name, out var value) && value.ValueKind != JsonValueKind.Null)
                        continue;
                    if (parameter.Alternative is not null &&
                        arguments.TryGetValue(parameter.Alternative, out var alternative) && alternative.ValueKind != JsonValueKind.Null)
                        continue;
                    var input = parameter.Alternative is null
                        ? $"Parameter '{parameter.Name}'"
                        : $"One of '{parameter.Name}' or '{parameter.Alternative}'";
                    throw new ArgumentException(
                        $"{input} is required for {tool.ProtocolTool.Name}.{canonicalAction}.");
                }

                // First reject options that do not apply to this action. Inspect accepted
                // objects before the SDK can bind duplicate or misspelled write options.
                foreach (var (name, value) in arguments)
                {
                    if (tool.ProtocolTool.Name == "batch" && name == "commands" && value.ValueKind == JsonValueKind.Array)
                    {
                        foreach (var command in value.EnumerateArray())
                            ValidateNestedArguments(command, direct: false, batchEntry: true);
                    }
                    else if (value.ValueKind is JsonValueKind.Object or JsonValueKind.Array)
                        ValidateNestedArguments(value, direct: true, schema: properties.GetProperty(name));
                }
            }
            catch (ArgumentException ex)
            {
                return ValueTask.FromResult(ExcelToolsBase.CreateToolResult(
                    ExcelToolsBase.SerializeToolError(tool.ProtocolTool.Name, null, ex), isError: true));
            }

            return next(request, cancellationToken);
        };

    private static void ValidateNestedArguments(JsonElement value, bool direct, bool batchEntry = false,
        JsonElement schema = default)
    {
        if (value.ValueKind == JsonValueKind.Array)
        {
            JsonElement items = default;
            if (schema.ValueKind == JsonValueKind.Object)
                schema.TryGetProperty("items", out items);
            foreach (var item in value.EnumerateArray())
                ValidateNestedArguments(item, direct, schema: items);
        }
        else if (value.ValueKind == JsonValueKind.Object)
        {
            // The SDK hides binding errors. Report unknown keys of closed option objects
            // here, preserving the SDK's case-insensitive spelling and open data objects.
            JsonElement properties = default;
            if (schema.ValueKind == JsonValueKind.Object &&
                schema.TryGetProperty("additionalProperties", out var extra) && extra.ValueKind == JsonValueKind.False)
                schema.TryGetProperty("properties", out properties);
            var names = new HashSet<string>(direct || batchEntry ? StringComparer.OrdinalIgnoreCase : StringComparer.Ordinal);
            foreach (var property in value.EnumerateObject())
            {
                if (!names.Add(property.Name))
                    throw new ArgumentException(direct
                        ? "A tool argument contains a duplicate property."
                        : "A batch command contains a duplicate property.");
                JsonElement nested = default;
                if (properties.ValueKind == JsonValueKind.Object && !properties.TryGetProperty(property.Name, out nested))
                {
                    nested = properties.EnumerateObject().FirstOrDefault(candidate =>
                        candidate.Name.Equals(property.Name, StringComparison.OrdinalIgnoreCase)).Value;
                    if (nested.ValueKind == JsonValueKind.Undefined)
                        throw new ArgumentException($"Unknown nested parameter '{property.Name}'.");
                }
                ValidateNestedArguments(property.Value, direct, schema: nested);
            }
        }
    }

    private static bool IsAdvertisedDefault(JsonElement value, JsonElement schema) =>
        value.ValueKind == JsonValueKind.Null ||
        (schema.TryGetProperty("default", out var defaultValue) && JsonElement.DeepEquals(value, defaultValue));

    private static void ValidateValueKind(string name, JsonElement value, JsonElement schema)
    {
        if (!schema.TryGetProperty("type", out var type))
            return;

        var types = type.ValueKind == JsonValueKind.Array
            ? type.EnumerateArray().Select(t => t.GetString()).ToArray()
            : [type.GetString()];
        var valid = types.Any(t => t switch
        {
            "null" => value.ValueKind == JsonValueKind.Null,
            "string" => value.ValueKind == JsonValueKind.String,
            "boolean" => value.ValueKind is JsonValueKind.True or JsonValueKind.False,
            "integer" => value.ValueKind == JsonValueKind.Number && value.TryGetInt64(out _),
            "number" => value.ValueKind == JsonValueKind.Number,
            "array" => value.ValueKind == JsonValueKind.Array,
            "object" => value.ValueKind == JsonValueKind.Object,
            _ => true
        });
        if (!valid)
            throw new ArgumentException($"Parameter '{name}' must have type {string.Join(" or ", types)}.");
    }
}
