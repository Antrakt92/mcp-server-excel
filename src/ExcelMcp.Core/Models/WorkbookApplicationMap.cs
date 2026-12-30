namespace Sbroenne.ExcelMcp.Core.Models;

/// <summary>Metadata only. No VBA source, connection strings or macro arguments.</summary>
public sealed class WorkbookApplicationMap
{
    /// <summary>Whether Excel protects the workbook tab structure.</summary>
    public bool StructureProtected { get; init; }
    /// <summary>Absent, accessible, locked or accessDenied.</summary>
    public string VbaStatus { get; internal set; } = "absent";
    /// <summary>Incomplete sections or unavailable metadata.</summary>
    public List<string> Limitations { get; } = [];
    /// <summary>Worksheets inspected in tab order.</summary>
    public List<ApplicationSheet> Worksheets { get; } = [];
    /// <summary>Accessible components including form modules.</summary>
    public List<ApplicationComponent> Components { get; } = [];
    /// <summary>Parsed declarations, not proof of event registration.</summary>
    public List<ApplicationProcedure> Procedures { get; } = [];
    /// <summary>Explicit cross-sheet A1 anchors in the requested preview only. Null when no preview was requested.</summary>
    public List<ApplicationReference>? PreviewReferences { get; internal set; }
    /// <summary>Top-level shapes, without reading embedded object instances.</summary>
    public List<ApplicationShape> Shapes { get; } = [];
}

/// <summary>Worksheet identity and protection.</summary>
public sealed record ApplicationSheet(string Name, string CodeName, bool ContentsProtected, bool DrawingsProtected, int ShapeCount);

/// <summary>VBA component and source line count.</summary>
public sealed record ApplicationComponent(string Name, string Kind, int Lines);

/// <summary>Declaration location in a VBA component.</summary>
public sealed record ApplicationProcedure(string Component, string Name, string Kind, int Line);

/// <summary>Simple OnAction target when identifiable. Null binding state means unavailable.</summary>
public sealed record ApplicationShape(string SheetName, string Name, int ShapeType, bool? HasAction, string? MacroName);

/// <summary>One explicit cross-sheet formula token, not an expanded dependency range.</summary>
public sealed record ApplicationReference(string SourceAddress, string TargetSheet, string TargetAnchor);
