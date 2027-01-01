using System.Runtime.InteropServices;
using Sbroenne.ExcelMcp.Core.Commands.Workbook;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("Feature", "Workbook")]
[Trait("Speed", "Fast")]
[Trait("RequiresExcel", "false")]
public sealed class WorkbookApplicationMapTests
{
    [Fact]
    [System.Diagnostics.CodeAnalysis.SuppressMessage("Usage", "CA2201", Justification = "Simulate Excel HRESULTs without starting Excel.")]
    public void OnAction_OnlyUnavailableMemberIsOptional()
    {
        Assert.Equal("dropDownActionsNotInspected", WorkbookCommands.ReadShapeAction(
            Office.MsoShapeType.msoFormControl, Excel.XlFormControl.xlDropDown,
            () => throw new InvalidOperationException(), out var dropDown));
        Assert.Null(dropDown);
        Assert.Equal("actionUnavailable", WorkbookCommands.ReadShapeAction(
            Office.MsoShapeType.msoFormControl, Excel.XlFormControl.xlButtonControl,
            () => throw new COMException("missing", unchecked((int)0x80020003)), out var target));
        Assert.Null(target);
        var failure = new COMException("Excel failed", unchecked((int)0x800A03EC));
        Assert.Same(failure, Assert.Throws<COMException>(() =>
            WorkbookCommands.ReadShapeAction(Office.MsoShapeType.msoFormControl,
                Excel.XlFormControl.xlButtonControl, () => throw failure, out _)));
    }

    [Theory]
    [InlineData("Run argument!private", null)]
    [InlineData("Run_1", "Run_1")]
    [InlineData("'A Book.xlsm'!Module.Run_1", "Module.Run_1")]
    [InlineData("Run \"private\"", null)]
    [InlineData("Run 34", null)]
    [InlineData("=EXEC()", null)]
    [InlineData("A..B", null)]
    public void OnAction_OnlySimpleTargets(string action, string? expected) =>
        Assert.Equal(expected, WorkbookCommands.MacroTarget(action));

    [Fact]
    public void Headers_BoundedWithLocationAndNoCommentDeclarations()
    {
        var map = new WorkbookApplicationMap();
        const string text = "' Public Sub Fake()\r\nPrivate Sub Run_Click()\r\nEnd Sub\r\nSub Second()\r\nEnd Sub";
        Assert.False(WorkbookCommands.AddHeaders(map, "Menu", text, 1, default));
        Assert.Equal(new ApplicationProcedure("Menu", "Run_Click", "Sub", 2), Assert.Single(map.Procedures));
        Assert.Equal("procedureLimit", Assert.Single(map.Limitations));
    }

    [Theory]
    [InlineData("SUM(Data:'Other Sheet'!A1)")]
    [InlineData("SUM(Data:Other!A1)")]
    [InlineData("SUM([1]Q1:Data!A1)")]
    [InlineData("SUM(Q1:Data!A1)")]
    [InlineData("SUM(Q1:'Other Sheet'!A1)")]
    [InlineData("SUM('Data:Other Sheet'!A1)")]
    [InlineData("SUM('Data':'Other Sheet'!A1)")]
    public void CrossSheetAnchors_ThreeDimensionalRangeHasNoSingleSheetTarget(string formula)
    {
        var links = new List<string>();
        Assert.Null(WorkbookPackageComparison.DirectReference(formula, "Other Sheet"));
        Assert.Null(WorkbookPackageComparison.DirectReference(formula, "Data"));
        Assert.Null(WorkbookPackageComparison.DirectReference(formula, "Here", (sheet, _) => links.Add(sheet)));
        Assert.Empty(links);
    }

    [Theory]
    [InlineData("SUM(Data!B6:Data!B8)")]
    [InlineData("SUM(Data!B6:'Data'!B8)")]
    [InlineData("SUM('Data'!B6:Data!B8)")]
    [InlineData("SUM(Data!B6 : Data!B8)")]
    public void CrossSheetAnchors_QualifiedRangeRetainsBothCellReferences(string formula)
    {
        var links = new List<(string, string)>();
        Assert.False(WorkbookPackageComparison.DirectReference(formula, "Data"));
        Assert.True(WorkbookPackageComparison.DirectReference(formula, "Here", (s, a) => links.Add((s, a))));
        Assert.Equal([("Data", "B6"), ("Data", "B8")], links);
    }

    [Fact]
    public void CrossSheetAnchors_IgnoreQuotedTextAndLocalReferences()
    {
        var links = new List<(string, string)>();
        bool? result = WorkbookPackageComparison.DirectReference(
            "='O''Brien'!$A$2+Other!C3+Here!C2+LEN(\"Other!D2\")", "Here", (s, a) => links.Add((s, a)));
        Assert.True(result);
        Assert.Equal([("O'Brien", "$A$2"), ("Other", "C3")], links);
    }
}
