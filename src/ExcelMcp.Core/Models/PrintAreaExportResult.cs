namespace Sbroenne.ExcelMcp.Core.Models;

/// <summary>Page count measured in the exported PDF.</summary>
public sealed class PrintAreaExportResult : OperationResult
{
    /// <summary>Actual PDF pages.</summary>
    public int PageCount { get; init; }
    /// <summary>One-based indices in the configured print area.</summary>
    public required int[] AreaIndices { get; init; }
}
