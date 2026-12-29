namespace Sbroenne.ExcelMcp.Core.Models;

/// <summary>Page count measured in the exported PDF.</summary>
public sealed class PrintAreaExportResult : OperationResult
{
    /// <summary>Actual PDF pages.</summary>
    public int PageCount { get; init; }
    /// <summary>One-based indices for sheetName. Empty for sheetNames, which reports indices per worksheet.</summary>
    public required int[] AreaIndices { get; init; }
    /// <summary>Worksheet contributions in PDF order.</summary>
    public required PrintAreaSheetResult[] Sheets { get; init; }
}

/// <summary>Configured areas and measured PDF page count for a worksheet.</summary>
public sealed record PrintAreaSheetResult(string SheetName, int[] AreaIndices, int PageCount);
