using System.Text.Json.Serialization;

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
    /// <summary>Fixed diagnostic code for the first failure, without parser messages.</summary>
    public string? ReasonCode { get; internal init; }
    /// <summary>Input that could not be inspected (before or after).</summary>
    public string? Side { get; internal init; }
    /// <summary>Validated ZIP entry name when a failure can be localized.</summary>
    public string? Part { get; internal init; }
    /// <summary>Worksheets matched by exact name, unknown until both layouts are available.</summary>
    public int? MatchedSheets { get; internal set; }
    /// <summary>Fully compared worksheet pairs. Partial change counts are discarded on failure.</summary>
    public int ComparedSheets { get; internal set; }
    /// <summary>Stored cell formulas with a #REF! token on matched worksheets in the original file.</summary>
    [JsonInclude]
    public int BrokenReferenceFormulasBefore { get; internal set; }
    /// <summary>Stored cell formulas with a #REF! token on matched worksheets in the second file.</summary>
    [JsonInclude]
    public int BrokenReferenceFormulasAfter { get; internal set; }
    /// <summary>Up to 128 original formula locations, including unchanged formulas on hidden worksheets.</summary>
    public List<WorkbookBrokenReferenceLocation> BrokenReferenceSamplesBefore { get; init; } = [];
    /// <summary>Up to 128 second-file formula locations, independent of the original sample.</summary>
    public List<WorkbookBrokenReferenceLocation> BrokenReferenceSamplesAfter { get; init; } = [];
    /// <summary>More original formulas were counted than sampled.</summary>
    public bool BrokenReferenceSamplesBeforeTruncated => BrokenReferenceFormulasBefore > BrokenReferenceSamplesBefore.Count;
    /// <summary>More second-file formulas were counted than sampled.</summary>
    public bool BrokenReferenceSamplesAfterTruncated => BrokenReferenceFormulasAfter > BrokenReferenceSamplesAfter.Count;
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
    /// <summary>Changed saved row hidden flags, independent of cell contents.</summary>
    public int RowVisibilityChanges { get; internal set; }
    /// <summary>Worksheets with a change to the default zeroHeight flag.</summary>
    public int DefaultRowVisibilityChanges { get; internal set; }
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

/// <summary>Location of a stored formula containing a #REF! token. Its expression and cache are omitted.</summary>
public sealed record WorkbookBrokenReferenceLocation(string SheetName, string Address);
