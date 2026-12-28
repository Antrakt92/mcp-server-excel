using System.Text.Json;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Commands;
using Sbroenne.ExcelMcp.Core.Models;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("Feature", "VBA")]
[Trait("Speed", "Fast")]
[Trait("RequiresExcel", "false")]
public sealed class VbaCompileValidationTests
{
    [Fact]
    public void MissingApproval_RejectsBeforeBatchAccess()
    {
        var error = Assert.Throws<OperationFailureException>(() => new VbaCommands().Compile(null!, approved: false));
        Assert.Equal(OperationFailureCategory.Permissions, error.ErrorCategory);
        Assert.Contains("Explicit approval", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ApprovalCannotAuthorizeAttachedWorkbook()
    {
        using var attached = new AttachedWorkbookBatch(null!,
            new OpenWorkbookInfo("owned-selection", "Synthetic.xlsm", "C:/synthetic/Synthetic.xlsm", 1, true, false));
        var error = Assert.Throws<OperationFailureException>(() => new VbaCommands().Compile(attached, approved: true));
        Assert.Equal(OperationFailureCategory.Permissions, error.ErrorCategory);
        Assert.Contains("Attached", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void DisabledBeforeExecution_IsNotEvidenceOfCompilation()
    {
        var result = VbaCommands.DescribeCompile(ExcelBatch.CompileObservation.Disabled, "Synthetic.xlsm");
        Assert.False(result.Success);
        Assert.False(result.CommandAttempted);
        Assert.Equal("disabled", result.Status);
        Assert.NotEmpty(result.ErrorMessage!);
    }

    [Fact]
    public void UnconfirmedAfterExecution_DoesNotClaimSuccess()
    {
        var result = VbaCommands.DescribeCompile(ExcelBatch.CompileObservation.Unconfirmed, "Synthetic.xlsm");
        Assert.False(result.Success);
        Assert.True(result.CommandAttempted);
        Assert.Equal("unconfirmed", result.Status);
        Assert.NotEmpty(result.ErrorMessage!);

        var wire = ResultJson.Read(JsonSerializer.Serialize(result, ResultJson.Options), "vba.compile",
            partialState: """{"diagnostics":{}}""");
        Assert.False(wire.Success);
        Assert.True(wire.CompletionUnconfirmed);
        Assert.Equal("unknown", wire.PartialState?["outcome"]?.GetValue<string>());
        Assert.True(wire.Data?["commandAttempted"]?.GetValue<bool>());
    }

    [Fact]
    public void ConfirmedTransition_ReportsOnlyCommandReturn()
    {
        var result = VbaCommands.DescribeCompile(ExcelBatch.CompileObservation.CommandReturned, "Synthetic.xlsm");
        Assert.True(result.Success);
        Assert.True(result.CommandAttempted);
        Assert.Equal("commandReturned", result.Status);
        Assert.Null(result.ErrorMessage);
        Assert.Equal("compile", result.Action);
        Assert.Equal("Synthetic.xlsm", result.FilePath);
    }
}
