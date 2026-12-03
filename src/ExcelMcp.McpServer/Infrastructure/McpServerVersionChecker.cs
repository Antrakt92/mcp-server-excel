using Sbroenne.ExcelMcp.Service;

namespace Sbroenne.ExcelMcp.McpServer.Infrastructure;

/// <summary>
/// Checks for MCP Server updates and provides version information.
/// </summary>
public static class McpServerVersionChecker
{
    /// <summary>
    /// Checks for updates and returns the latest version if an update is available.
    /// </summary>
    /// <returns>Latest version string if update available, null otherwise.</returns>
    public static Task<string?> CheckForUpdateAsync(CancellationToken cancellationToken = default) =>
        CheckForUpdateAsync(GetCurrentVersion,
            token => ReleaseVersionChecker.GetLatestVersionAsync(ReleaseVersionChecker.McpServerUserAgent, token),
            cancellationToken);

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "Optional release notification must not affect MCP host availability or tool outcomes; failed version metadata is omitted.")]
    internal static async Task<string?> CheckForUpdateAsync(
        Func<string> currentVersionProvider,
        Func<CancellationToken, Task<string?>> latestVersionProvider,
        CancellationToken cancellationToken = default)
    {
        try
        {
            var currentVersion = currentVersionProvider();
            var latestVersion = await latestVersionProvider(cancellationToken);

            if (latestVersion != null && ReleaseVersionChecker.CompareVersions(currentVersion, latestVersion) < 0)
            {
                return latestVersion;
            }

            return null;
        }
        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>
    /// Gets the current version of the MCP Server.
    /// </summary>
    public static string GetCurrentVersion() =>
        ReleaseVersionChecker.ReadCurrentVersion(typeof(McpServerVersionChecker).Assembly);
}
