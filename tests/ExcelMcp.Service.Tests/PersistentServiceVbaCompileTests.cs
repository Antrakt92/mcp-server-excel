using Sbroenne.ExcelMcp.Core.Models;
using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

[Collection("ServiceWorkflow")]
[Trait("Layer", "Service")]
[Trait("Category", "Integration")]
[Trait("RequiresExcel", "true")]
[Trait("Feature", "VBA")]
public sealed class PersistentServiceVbaCompileTests(PersistentServiceVbaFixture fixture) :
    PersistentServiceVbaTestBase(fixture), IClassFixture<PersistentServiceVbaFixture>
{
    [Fact]
    public async Task Compile_WithoutApproval_LeavesProjectAccessibleAndSourceUnchanged()
    {
        const string module = "CompileDenied";
        var batch = _fixture.BatchToken;
        Import(batch, module, "Public Sub CheckDenied()\n    Debug.Print 1\nEnd Sub");
        var before = RequireSuccess(_scriptCommands.View(batch, module)).Code;

        var response = await _fixture.SendForFailureAsync("vba.compile", new { approved = false });

        Assert.Equal(OperationFailureCategory.Permissions.ToString(), response.ErrorCategory);
        Assert.Contains("Explicit approval", response.ErrorMessage, StringComparison.Ordinal);
        Assert.Equal(before, RequireSuccess(_scriptCommands.View(batch, module)).Code);
    }

    [Fact]
    public void Compile_ApprovedSyntheticProject_ReportsTransitionWithoutExecutingCode()
    {
        const string module = "CompileProbe";
        const string code = "Public Sub ProbeCompile()\n    ThisWorkbook.Sheets(1).Range(\"A1\").Value = \"ran\"\nEnd Sub";
        var batch = _fixture.BatchToken;
        Import(batch, module, code);
        var before = RequireSuccess(_scriptCommands.View(batch, module)).Code;
        var marker = Assert.Single(Assert.Single(RequireSuccess(_commands.GetValues(batch, "Sheet1", "A1")).Values));
        Assert.NotEqual("ran", marker?.ToString());

        var result = RequireSuccess(_scriptCommands.Compile(batch, approved: true));

        Assert.Equal("commandReturned", result.Status);
        Assert.True(result.CommandAttempted);
        Assert.Equal(before, RequireSuccess(_scriptCommands.View(batch, module)).Code);
        Assert.Equal(marker, Assert.Single(Assert.Single(RequireSuccess(_commands.GetValues(batch, "Sheet1", "A1")).Values)));
    }
}
