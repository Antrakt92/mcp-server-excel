namespace Sbroenne.ExcelMcp.Core.Models;

/// <summary>Bounded saved worksheet diagnostics. No calculation, cell content or formula text.</summary>
public sealed class WorkbookPrintAuditResult : ResultBase
{
    /// <summary>Only saved cache metadata is inspected. No recalculation or freshness check.</summary>
    public string CacheEvidence { get; } = "savedOnly";
    /// <summary>Saved results cannot establish whether user-defined functions ran or are available.</summary>
    public string UdfVerification { get; } = "notPerformed";
    /// <summary>Whether every requested worksheet, area and formula was resolved and reported.</summary>
    public required bool Complete { get; init; }
    /// <summary>True when cell coverage and visibility were fully determined on every selected sheet.</summary>
    public bool ScanComplete => Sheets.Count > 0 && Sheets.All(sheet => sheet.ScanComplete);
    /// <summary>Distinct reasons for incomplete diagnostics across the selection.</summary>
    public IReadOnlyList<string> ReasonCodes => Sheets.Count == 0 ? ["noVisibleWorksheets"] :
        Sheets.SelectMany(sheet => sheet.ReasonCodes).Distinct(StringComparer.Ordinal).ToArray();
    /// <summary>Visible errors take priority over unknown results.</summary>
    public string PrintAreaStatus => Sheets.Any(sheet => sheet.VisibleErrors > 0) ? "visibleErrors" :
        Sheets.Count == 0 || Sheets.Any(sheet => sheet.PrintAreaStatus == "unknown") ? "unknown" : "noVisibleErrors";
    /// <summary>True when cell details were intentionally omitted.</summary>
    public bool SummaryOnly { get; init; }
    /// <summary>Requested worksheet, or visible worksheets in tab order.</summary>
    public required IReadOnlyList<WorkbookPrintSheetAudit> Sheets { get; init; }
}

/// <summary>Saved cell diagnostics inside the union of selected rectangles. Counts include hidden cells.</summary>
public sealed class WorkbookPrintSheetAudit
{
    /// <summary>Saved worksheet name.</summary>
    public required string SheetName { get; init; }
    /// <summary>printArea, range, hiddenSheet, noPrintArea or unsupportedPrintArea.</summary>
    public required string Scope { get; init; }
    /// <summary>False for unavailable scope, unresolved references, or truncated detail.</summary>
    public bool Complete => ReasonCodes.Count == 0;
    /// <summary>Whether the requested cells and visibility could be scanned, independent of detail limits.</summary>
    public bool ScanComplete { get; internal set; } = true;
    /// <summary>Unique machine-readable causes of incomplete diagnostics.</summary>
    public IReadOnlyList<string> ReasonCodes => _reasons;
    /// <summary>Visible saved errors, unknown visibility or cache coverage, or no visible saved errors.</summary>
    public string PrintAreaStatus => VisibleErrors > 0 ? "visibleErrors" :
        !ScanComplete || MissingVisibleCache ? "unknown" : "noVisibleErrors";

    private readonly List<string> _reasons = [];
    internal bool MissingVisibleCache { get; set; }
    internal void MarkIncomplete(string reason, bool scanIncomplete = false)
    {
        if (!_reasons.Contains(reason))
            _reasons.Add(reason);
        if (scanIncomplete)
            ScanComplete = false;
    }

    /// <summary>Distinct saved hidden rows in scope.</summary>
    public int HiddenRows { get; internal set; }
    /// <summary>Distinct saved hidden columns in scope.</summary>
    public int HiddenColumns { get; internal set; }
    /// <summary>Number of cells carrying a formula element in scope.</summary>
    public int FormulaCount { get; internal set; }
    /// <summary>Cells with a saved #REF! token outside literals, independent of the cached result.</summary>
    public int BrokenReferenceCells { get; internal set; }
    /// <summary>Distinct shared indexes with a member or declared range intersecting the selection.</summary>
    public int SharedFormulaGroups { get; internal set; }
    /// <summary>Structurally resolved groups with fewer shared members than cells in their full rectangle.
    /// Standalone formulas can override individual cells, so sparsity alone is informational.</summary>
    public int SparseSharedFormulaGroups { get; internal set; }
    /// <summary>Formula cells in scope without a saved result.</summary>
    public int MissingCaches { get; internal set; }
    /// <summary>Visible cells with a saved error in scope.</summary>
    public int VisibleErrors { get; internal set; }
    /// <summary>Cells with a saved error in a hidden row or column in scope.</summary>
    public int HiddenErrors { get; internal set; }
    /// <summary>Saved errors in scope whose row or column visibility could not be established.</summary>
    public int UnknownVisibilityErrors { get; internal set; }
    /// <summary>Saved error cells outside the requested rectangles.</summary>
    public int OutsideErrors { get; internal set; }
    /// <summary>Detail limit reached. Counts still cover the whole scope.</summary>
    public bool Truncated { get; internal set; }
    /// <summary>Formula and error cells in scope, up to 1,024 details across the workbook.</summary>
    public IReadOnlyList<WorkbookPrintCell> Cells { get; internal set; } = [];
}

/// <summary>Classification of a saved formula or error cell, omitting its contents.</summary>
public sealed record WorkbookPrintCell(
    string Address, string FormulaKind, string CacheState,
    [property: System.Text.Json.Serialization.JsonIgnore(Condition = System.Text.Json.Serialization.JsonIgnoreCondition.Never)]
    bool? DirectSheetReference,
    bool HiddenRow,
    bool HiddenColumn)
{
    /// <summary>True when the saved formula contains a broken reference token.</summary>
    [System.Text.Json.Serialization.JsonIgnore(Condition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingDefault)]
    public bool HasBrokenReferenceToken { get; init; }
    /// <summary>False when neither a hidden nor a visible cell can be confirmed from saved markup.</summary>
    public bool VisibilityKnown { get; init; } = true;
}
