using System.Text.Json;
using System.Text.Json.Serialization;
using Sbroenne.ExcelMcp.Core.Models;

namespace Sbroenne.ExcelMcp.Core.Commands.Range;

/// <summary>A bounded, ordered set of edits on one worksheet.</summary>
/// <param name="Edits">Single-cell edits, in application order.</param>
public sealed record RangePatchOptions(IReadOnlyList<RangeCellEdit> Edits);

/// <summary>One edit guarded by exact existing content.</summary>
/// <param name="Address">A sheet-local A1 cell address.</param>
/// <param name="Expected">Content required before writing.</param>
/// <param name="Replacement">Content to write.</param>
public sealed record RangeCellEdit(string Address, RangeCellState Expected, RangeCellState Replacement);

/// <summary>Undefined distinguishes an omitted value from a requested blank (JSON null).</summary>
public sealed record RangeCellState
{
    /// <summary>One literal scalar or blank.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public JsonElement Value { get; init; }

    /// <summary>An explicit A1 formula, mutually exclusive with Value.</summary>
    public string? Formula { get; init; }
}

/// <summary>Read-only preflight of a proposed patch. No address is reserved.</summary>
public sealed class RangePatchPreviewResult : ResultBase
{
    /// <summary>Sheet on which all targets were checked.</summary>
    public required string SheetName { get; init; }
    /// <summary>Number of expectations tested, including unchanged cells.</summary>
    public required int CheckedCount { get; init; }
    /// <summary>Cells whose expected contents differed.</summary>
    public required List<string> ConflictAddresses { get; init; }
    /// <summary>Proposed setter calls in order, empty for conflicts and unchanged edits.</summary>
    public required List<string> WouldWriteAddresses { get; init; }
    /// <summary>True when all expectations matched during this observation.</summary>
    public bool CanApply => ConflictAddresses.Count == 0;
}

/// <summary>The observed result of a conditional patch.</summary>
public sealed class RangePatchResult : ResultBase
{
    /// <summary>The targeted worksheet.</summary>
    public required string SheetName { get; init; }
    /// <summary>Addresses for which Excel returned from the native write.</summary>
    public List<string> WriteReturnedAddresses { get; } = [];
    /// <summary>Addresses last observed holding the requested content.</summary>
    public List<string> ConfirmedAddresses { get; } = [];
    /// <summary>Addresses that did not match a precondition or final readback.</summary>
    public List<string> ConflictAddresses { get; } = [];
    /// <summary>Address whose setter or immediate readback could not be confirmed.</summary>
    public string? UnconfirmedAddress { get; set; }
    /// <summary>True if Excel returned different content in the immediate readback.</summary>
    public bool ReadbackMismatch { get; set; }
    /// <summary>Machine-readable classification of a content conflict.</summary>
    public string? ErrorCategory { get; set; }
}

/// <summary>An Excel failure with observations from a patch already in progress.</summary>
/// <param name="state">The observations at the point of failure.</param>
/// <param name="cause">The original Excel or readback failure.</param>
public sealed class RangePatchException(RangePatchResult state, Exception cause)
    : InvalidOperationException($"Excel did not confirm the patch at {state.UnconfirmedAddress ?? "final verification"}.", cause)
{
    /// <summary>The observations at the point of failure.</summary>
    public RangePatchResult State { get; } = state;
}
