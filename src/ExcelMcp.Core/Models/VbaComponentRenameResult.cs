namespace Sbroenne.ExcelMcp.Core.Models;

/// <summary>Observed component identity after an in-place VBA rename.</summary>
public sealed class VbaComponentRenameResult : OperationResult
{
    /// <summary>Component name read before the operation.</summary>
    public required string PreviousName { get; init; }

    /// <summary>Component name read back from Excel.</summary>
    public required string ComponentName { get; init; }

    /// <summary>Kind of component as reported by VBA.</summary>
    public required string ComponentType { get; init; }

    /// <summary>Whether the observed component name changed, including its casing.</summary>
    public required bool Changed { get; init; }

    /// <summary>Visible tab name for a worksheet component.</summary>
    public string? WorksheetName { get; init; }

    /// <summary>Observed CodeName for a worksheet component.</summary>
    public string? WorksheetCodeName { get; init; }
}
