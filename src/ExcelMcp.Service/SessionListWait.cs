using System.Diagnostics;
using System.Text.Json;

namespace Sbroenne.ExcelMcp.Service;

internal static class SessionListWait
{
    internal static int ParseSeconds(string? args)
    {
        if (string.IsNullOrWhiteSpace(args))
            return 0;
        using var document = JsonDocument.Parse(args);
        if (!document.RootElement.TryGetProperty("waitReadySeconds", out var value))
            return 0;
        if (value.ValueKind != JsonValueKind.Number || !value.TryGetInt32(out int seconds) || seconds is < 0 or > 5)
            throw new ArgumentException("waitReadySeconds must be a whole number from 0 through 5.");
        return seconds;
    }

    // Re-read published status only. Never dispatch an operation to the worker or infer readiness from elapsed time.
    internal static async Task<ServiceResponse> ReadAsync(Func<ServiceResponse> snapshot, int seconds, CancellationToken cancellationToken)
    {
        long start = Stopwatch.GetTimestamp();
        var result = snapshot();
        while (seconds > 0 && result.Success && HasUnknownReadiness(result.Result!))
        {
            var remaining = TimeSpan.FromSeconds(seconds) - Stopwatch.GetElapsedTime(start);
            if (remaining <= TimeSpan.Zero)
                break;
            await Task.Delay((int)Math.Min(200, Math.Ceiling(remaining.TotalMilliseconds)), cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            result = snapshot();
        }
        return result;
    }

    private static bool HasUnknownReadiness(string json)
    {
        using var document = JsonDocument.Parse(json);
        return document.RootElement.GetProperty("sessions").EnumerateArray().Any(row =>
            row.TryGetProperty("excelState", out var state) && state.ValueEquals("unknown")
            && row.GetProperty("canClose").ValueKind == JsonValueKind.False
            && row.GetProperty("operationPending").ValueKind == JsonValueKind.False
            && !row.TryGetProperty("statusSnapshot", out _));
    }
}
