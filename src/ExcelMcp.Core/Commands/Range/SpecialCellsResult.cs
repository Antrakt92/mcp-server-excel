using System.Text.Json.Serialization;
using Sbroenne.ExcelMcp.Core.Models;

namespace Sbroenne.ExcelMcp.Core.Commands.Range;

/// <summary>Complete native cell discovery for an explicitly requested scope.</summary>
public sealed class SpecialCellsResult : ResultBase
{
    /// <summary>The resolved worksheet name, including for named-range requests.</summary>
    public string SheetName { get; set; } = string.Empty;

    /// <summary>The resolved requested scope, as an absolute A1 address.</summary>
    public string RangeAddress { get; set; } = string.Empty;

    /// <summary>The requested cell category.</summary>
    public SpecialCellKind CellKind { get; set; }

    /// <summary>All matching rectangular areas as absolute A1 addresses, ordered by position.</summary>
    public List<string> Areas { get; set; } = [];

    /// <summary>The exact total number of matching cells, not the number of areas.</summary>
    public long CellCount { get; set; }

    /// <summary>Coverage of the requested cells, present only for the visible selector.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public CellVisibilitySummary? Visibility { get; set; }
}

/// <summary>Visibility across the distinct cells of the requested areas.</summary>
public sealed record CellVisibilitySummary(long TotalCellCount, long VisibleCellCount)
{
    /// <summary>Cells hidden by rows, columns or filters, counting intersections once.</summary>
    public long HiddenCellCount => TotalCellCount - VisibleCellCount;

    /// <summary>Share of visible cells on a scale from 0 to 100.</summary>
    public decimal VisiblePercent => 100m * VisibleCellCount / TotalCellCount;

    /// <summary>Classification from the exact counts before any display rounding.</summary>
    public string State => VisibleCellCount == 0 ? "fullyHidden"
        : VisibleCellCount == TotalCellCount ? "fullyVisible" : "mixed";
}
