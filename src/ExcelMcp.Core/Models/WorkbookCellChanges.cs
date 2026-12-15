namespace Sbroenne.ExcelMcp.Core.Models;

/// <summary>Counts for saved cell records on worksheets matched by exact name.</summary>
public sealed class WorkbookCellChanges
{
    /// <summary>All counts are available, even when the sample is abbreviated.</summary>
    public bool Complete => !Unsupported;
    /// <summary>More differences were counted than could be sampled.</summary>
    public bool Truncated { get; internal set; }
    /// <summary>Unsupported data or an input limit prevented reliable counts.</summary>
    public bool Unsupported { get; internal set; }
    /// <summary>Changed non-formula values, including additions and removals.</summary>
    public int Constants { get; internal set; }
    /// <summary>Changed, added or removed formula definitions.</summary>
    public int Formulas { get; internal set; }
    /// <summary>Different cached results where both cells are formulas.</summary>
    public int Caches { get; internal set; }
    /// <summary>Changes to saved direct cell formatting.</summary>
    public int Styles { get; internal set; }
    /// <summary>New physical row records on common sheets.</summary>
    public int AddedRows { get; internal set; }
    /// <summary>Missing physical row records on common sheets.</summary>
    public int RemovedRows { get; internal set; }
    /// <summary>Worksheet names present only after.</summary>
    public int AddedSheets { get; internal set; }
    /// <summary>Worksheet names present only before.</summary>
    public int RemovedSheets { get; internal set; }
    /// <summary>Up to 128 locations without values or expressions.</summary>
    public List<WorkbookCellChangeSample> Samples { get; } = [];

    internal void Sample(string kind, string sheetName, string? address = null)
    {
        if (Samples.Count < 128)
            Samples.Add(new(kind, sheetName, address));
        else
            Truncated = true;
    }
}

/// <summary>A worksheet, optional row or cell address, and change category.</summary>
public sealed record WorkbookCellChangeSample(string Kind, string SheetName, string? Address);
