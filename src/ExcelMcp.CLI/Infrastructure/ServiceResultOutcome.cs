using System.Text.Json;
using Sbroenne.ExcelMcp.Service;

namespace Sbroenne.ExcelMcp.CLI.Infrastructure;

internal static class ServiceResultOutcome
{
    // Match the CLI outcome without letting malformed telemetry input replace
    // the original response returned to the caller.
    internal static string? ErrorCategory(ServiceResponse response, ServiceRequest request)
    {
        try
        {
            return response.ReadCommandResult(request.Command, requestSessionId: request.SessionId).Error?["category"]?.GetValue<string>();
        }
        catch (JsonException)
        {
            return "InvalidResponse";
        }
        catch (ArgumentException)
        {
            // JsonObject can reject duplicate response properties on first access.
            return "InvalidResponse";
        }
    }
}
