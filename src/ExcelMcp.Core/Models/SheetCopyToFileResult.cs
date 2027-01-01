namespace Sbroenne.ExcelMcp.Core.Models;

/// <summary>Destination confirmed after saving a worksheet copy. FilePath identifies the source.</summary>
public sealed class SheetCopyToFileResult : OperationResult
{
    /// <summary>Local path of the saved destination workbook.</summary>
    public required string TargetFile { get; init; }

    /// <summary>Actual name of the copied worksheet in the destination workbook.</summary>
    public required string TargetSheetName { get; init; }
}
