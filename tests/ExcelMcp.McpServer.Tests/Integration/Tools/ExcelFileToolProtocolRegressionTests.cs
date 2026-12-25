// Copyright (c) Sbroenne. All rights reserved.
// Licensed under the MIT License.

using Sbroenne.ExcelMcp.Tests.Helpers;
using Xunit;
using Xunit.Abstractions;

namespace Sbroenne.ExcelMcp.McpServer.Tests.Integration.Tools;

/// <summary>
/// End-to-end regressions for file tool behavior through the MCP protocol.
/// These tests use the real transport and server pipeline instead of calling tool methods directly.
/// </summary>
[Collection("ProgramTransport")]
[Trait("Category", "Integration")]
[Trait("Speed", "Medium")]
[Trait("Layer", "McpServer")]
[Trait("Feature", "File")]
[Trait("RequiresExcel", "true")]
public sealed class ExcelFileToolProtocolRegressionTests : McpIntegrationTestBase
{
    public ExcelFileToolProtocolRegressionTests(ITestOutputHelper output)
        : base(output, "ExcelFileToolProtocolRegressionClient")
    {
    }

    private static string? GetConfiguredIrmTestFilePath()
    {
        var irmTestFile = Environment.GetEnvironmentVariable("TEST_IRM_FILE");
        return !string.IsNullOrWhiteSpace(irmTestFile) && File.Exists(irmTestFile)
            ? Path.GetFullPath(irmTestFile)
            : null;
    }

    [Theory]
    [InlineData("\tDRMDataSpace", false)]
    [InlineData("DRMEncryptedDataSpace", true)]
    public async Task FileOpen_HiddenIrmWorkbook_RequiresInteractiveOpenWithoutCreatingSession(
        string dataSpace, bool readOnly)
    {
        var path = Path.Join(CreateTempDirectory("IrmPreflight"), "synthetic.xlsx");
        OleDataSpaceTestFile.Write(path, dataSpace);
        byte[] before = await File.ReadAllBytesAsync(path);
        await AssertHiddenIrmRefusedAsync(path, readOnly);
        Assert.Equal(before, await File.ReadAllBytesAsync(path));
    }

    [ConfiguredIrmFact]
    [Trait("RunType", "OnDemand")]
    public async Task FileOpen_RealIrmWorkbook_ReturnsWithinTimeoutBudget_WhenConfigured()
    {
        // Real IRM/AIP workbooks require local auth state and are intentionally opt-in only.
        var irmTestFile = GetConfiguredIrmTestFilePath()
            ?? throw new InvalidOperationException("Configured IRM test fixture was unavailable after test discovery.");

        await AssertHiddenIrmRefusedAsync(irmTestFile, readOnly: false);
    }

    private async Task AssertHiddenIrmRefusedAsync(string path, bool readOnly)
    {
        using var validation = ParseJsonResult(await CallToolAsync("file_read", new()
        {
            ["action"] = "test",
            ["file_path"] = path
        }), "file test");
        Assert.False(validation.RootElement.GetProperty("success").GetBoolean());
        Assert.True(validation.RootElement.GetProperty("isIrmProtected").GetBoolean());
        Assert.True(validation.RootElement.GetProperty("requiresVisibleSession").GetBoolean());
        Assert.False(validation.RootElement.GetProperty("canOpen").GetBoolean());

        var stopwatch = System.Diagnostics.Stopwatch.StartNew();
        var reply = await CallToolAsync("file", new()
        {
            ["action"] = "open",
            ["file_path"] = path,
            ["read_only"] = readOnly,
            ["timeout_seconds"] = 15
        }, TimeSpan.FromSeconds(20));
        Assert.True(stopwatch.Elapsed < TimeSpan.FromSeconds(20));
        using var result = ParseJsonResult(reply, "file open");
        var root = result.RootElement;
        var sessionId = root.TryGetProperty("workbook_session_id", out var session) ? session.GetString() : null;
        if (!string.IsNullOrEmpty(sessionId))
            TrackSession(sessionId);
        Assert.False(root.GetProperty("success").GetBoolean());
        var message = root.GetProperty("errorMessage").GetString();
        Assert.Contains("IRM/AIP-protected workbook", message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("show=true", message, StringComparison.OrdinalIgnoreCase);
        Assert.True(string.IsNullOrEmpty(sessionId));
        using var list = ParseJsonResult(await CallToolAsync("file_read", new() { ["action"] = "list" }), "file list");
        Assert.True(list.RootElement.GetProperty("success").GetBoolean());
        Assert.Empty(list.RootElement.GetProperty("sessions").EnumerateArray());
    }
}
