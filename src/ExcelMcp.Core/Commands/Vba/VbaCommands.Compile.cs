using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;

namespace Sbroenne.ExcelMcp.Core.Commands;

public partial class VbaCommands
{
    /// <inheritdoc />
    public VbaCompileResult Compile(IExcelBatch batch, bool approved)
    {
        if (!approved)
            throw new OperationFailureException(OperationFailureCategory.Permissions,
                "VBA compilation can display a blocking editor dialog. Explicit approval is required.");
        if (batch is not ExcelBatch owner || !owner.IsWritableCompileOwner)
            throw new OperationFailureException(OperationFailureCategory.Permissions,
                "VBA compilation requires a single owned, writable Excel session. Attached sessions are refused.");
        EnsureVbaFile(owner.WorkbookPath);

        return owner.Execute((context, _) =>
        {
            var attempted = false;
            try
            {
                return DescribeCompile(owner.CompileVba(context, out attempted), context.WorkbookPath);
            }
            catch (Exception ex) when (attempted)
            {
                throw new OperationCompletionUnconfirmedException(
                    "VBA Compile was requested but its outcome is unknown. Inspect Excel before continuing.", ex);
            }
        });
    }

    internal static VbaCompileResult DescribeCompile(ExcelBatch.CompileObservation observed, string path)
    {
        const string returned = "Excel's Compile command returned and became disabled for the same selected project. Verify behavior separately.";
        const string disabled = "The VBA Compile command was disabled. Compilation was not requested and existing compile status is unknown.";
        const string unconfirmed = "The VBA Compile command was requested but completion could not be confirmed. Inspect Excel before continuing.";
        var success = observed == ExcelBatch.CompileObservation.CommandReturned;
        var skipped = observed == ExcelBatch.CompileObservation.Disabled;
        return new VbaCompileResult
        {
            Success = success,
            FilePath = path,
            Action = "compile",
            Status = success ? "commandReturned" : skipped ? "disabled" : "unconfirmed",
            CommandAttempted = !skipped,
            Message = success ? returned : null,
            ErrorMessage = success ? null : skipped ? disabled : unconfirmed
        };
    }
}
