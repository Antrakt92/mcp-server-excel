using System.Text.Json;
using Sbroenne.ExcelMcp.CLI.Tests.Helpers;
using Sbroenne.ExcelMcp.Service;
using Xunit;

namespace Sbroenne.ExcelMcp.CLI.Tests.Integration;

[Collection("Service")]
[Trait("Category", "Integration")]
[Trait("Feature", "Range")]
[Trait("Layer", "CLI")]
[Trait("RequiresExcel", "false")]
[Trait("Speed", "Fast")]
public sealed class RangePatchContractCliTests
{
    [Fact]
    public async Task UnconfirmedPatchStopsBeforeSaveByDefault()
    {
        var requests = new List<string>();
        var result = await InProcessCliHelper.RunAsync(["batch", "--session", "session"], request =>
        {
            requests.Add(request.Command);
            return new ServiceResponse
            {
                Success = false,
                ErrorCategory = "ComInterop",
                ErrorMessage = "Formula assignment failed.",
                PartialState = """{"outcome":"unknown","unconfirmedAddress":"C2"}"""
            };
        }, """[{"command":"range.patch-cells","args":{"sheetName":"Sheet1","patchOptions":{"edits":[{"address":"C2","expected":{"value":2},"replacement":{"formula":"=SUM("}}]}}},{"command":"session.save"}]""");

        Assert.Equal("range.patch-cells", Assert.Single(requests));
        Assert.Equal(1, result.ExitCode);
        using var output = JsonDocument.Parse(result.Stdout);
        Assert.Equal("C2", output.RootElement.GetProperty("partialState").GetProperty("unconfirmedAddress").GetString());
    }

    [Theory]
    [InlineData("patch-cells")]
    [InlineData("preview-patch")]
    public async Task PatchRoutesFormulaSeparatelyFromExplicitBlankAndPreservesConflict(string action)
    {
        ServiceRequest? captured = null;
        var result = await InProcessCliHelper.RunAsync(
        [
            "range", action, "--session", "session-1", "--sheet-name", "Sheet1",
            "--patch-options", """{"edits":[{"address":"A1","expected":{"formula":"=1"},"replacement":{"value":null}}]}"""
        ], request =>
        {
            captured = request;
            return new ServiceResponse
            {
                Success = true,
                Result = """{"success":false,"errorMessage":"Cell contents differ at A1.","errorCategory":"Conflict","conflictAddresses":["A1"]}"""
            };
        });
        Assert.NotNull(captured);
        Assert.Equal("range." + action, captured.Command);
        using var args = JsonDocument.Parse(captured.Args!);
        var edit = args.RootElement.GetProperty("patchOptions").GetProperty("edits")[0];
        Assert.Equal("=1", edit.GetProperty("expected").GetProperty("formula").GetString());
        Assert.False(edit.GetProperty("expected").TryGetProperty("value", out _));
        Assert.Equal(JsonValueKind.Null, edit.GetProperty("replacement").GetProperty("value").ValueKind);
        Assert.NotEqual(0, result.ExitCode);
        Assert.Contains("A1", result.Stdout + result.Stderr, StringComparison.Ordinal);
    }
}
