using System.Net.Http.Json;
using System.Reflection;
using System.Text.Json.Serialization;

namespace Sbroenne.ExcelMcp.Service;

/// <summary>
/// Reads and compares release versions for CLI and MCP update notifications.
/// </summary>
internal static class ReleaseVersionChecker
{
    internal const string CliUserAgent = "ExcelMcp-CLI";
    internal const string McpServerUserAgent = "ExcelMcp-McpServer";
    private static readonly TimeSpan Timeout = TimeSpan.FromSeconds(5);

    /// <summary>
    /// Checks GitHub Releases for the latest version.
    /// </summary>
    /// <returns>Latest version string, or null if check failed.</returns>
    internal static async Task<string?> GetLatestVersionAsync(
        string userAgent, CancellationToken cancellationToken = default)
    {
        using var httpClient = new HttpClient { Timeout = Timeout };
        httpClient.DefaultRequestHeaders.UserAgent.ParseAdd(userAgent);
        return await GetLatestVersionAsync(httpClient, cancellationToken);
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "Optional release-notification lookup must not fail CLI or MCP execution; unavailable version metadata is omitted, never used as a workbook operation result.")]
    internal static async Task<string?> GetLatestVersionAsync(HttpClient httpClient, CancellationToken cancellationToken = default)
    {
        try
        {
            var response = await httpClient.GetFromJsonAsync<GitHubReleaseResponse>(DistributionInfo.LatestReleaseApiUrl, cancellationToken);

            return response?.TagName?.TrimStart('v');
        }
        catch (Exception)
        {
            // Network error, timeout, etc. — return null to indicate check failed
            return null;
        }
    }

    internal static string ReadCurrentVersion(Assembly assembly)
    {
        var informational = assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion;
        // Strip build metadata, leaving the published version for comparison.
        return informational?.Split('+')[0] ?? assembly.GetName().Version?.ToString() ?? "0.0.0";
    }

    internal static int CompareVersions(string current, string latest)
    {
        if (Version.TryParse(current, out var currentVer) && Version.TryParse(latest, out var latestVer))
            return currentVer.CompareTo(latestVer);
        return string.Compare(current, latest, StringComparison.Ordinal);
    }

    private sealed class GitHubReleaseResponse
    {
        [JsonPropertyName("tag_name")]
        public string? TagName { get; set; }
    }
}
