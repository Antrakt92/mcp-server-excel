using System.Text.Json;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

public sealed partial class WorkbookPackageStructureTests
{
    private string ArrayFixture(string data) =>
        Workbook(extraParts: [("xl/worksheets/sheet1.xml", SheetXml(data))]);

    [Fact]
    public void CompareCells_BrokenReferencesCountStoredFormulasOnceEvenOutsidePrintAreas()
    {
        string Create(string formula) => ArrayFixture($"""
            <row r="1" hidden="1">
              <c r="A1"><f t="array" ref="A1:B1">{formula}</f><v>4</v></c>
              <c r="B1"><v>5</v></c>
              <c r="C1"><f>IF(1,"#REF!",0)</f></c>
              <c r="D1"><f t="shared" si="4" ref="D1:E1">#REF!+3</f></c>
              <c r="E1"><f t="shared" si="4"/></c>
            </row>
            """);
        string before = Create("#REF!+#REF!");
        var same = WorkbookPackageComparison.Compare(before, before, null, default, includeCellChanges: true);
        Assert.True(same.MatchesAllowlist);
        Assert.Equal(2, same.CellChanges!.BrokenReferenceFormulasBefore);
        Assert.Equal(2, same.CellChanges.BrokenReferenceFormulasAfter);
        Assert.Empty(same.CellChanges.Samples);

        var changed = WorkbookPackageComparison.Compare(before, Create("2+2"), null, default, includeCellChanges: true);
        Assert.Equal(2, changed.CellChanges!.BrokenReferenceFormulasBefore);
        Assert.Equal(1, changed.CellChanges.BrokenReferenceFormulasAfter);
    }

    [Fact]
    public void CompareCells_ArrayDistinguishesSingleCellFormulaFromNormalFormula()
    {
        string Create(string attrs) => ArrayFixture($"<row r='1'><c r='A1'><f {attrs}>SUM(B1:B3)</f><v>4</v></c></row>");
        string single = Create("t='array' ref='A1'");
        var same = WorkbookPackageComparison.Compare(single, Create("t='array' ref='$A$1:$A$1'"), null,
            default, includeCellChanges: true);
        Assert.False(same.MatchesAllowlist);
        Assert.True(same.CellChanges!.Complete);
        Assert.Empty(same.CellChanges.Samples);

        var changed = WorkbookPackageComparison.Compare(single, Create(""), null, default, includeCellChanges: true);
        var cells = changed.CellChanges!;
        Assert.True(cells.Complete);
        Assert.Equal(1, cells.Formulas);
        Assert.Equal(0, cells.Constants);
        Assert.Equal(0, cells.Caches);
        Assert.Equal(new WorkbookCellChangeSample("formula", "Data", "A1"), Assert.Single(cells.Samples));
    }

    [Fact]
    public void CompareCells_ArrayMembersHaveCachesEvenWithoutStoredCells()
    {
        string Create(string follower, string value) => ArrayFixture($"""
            <row r="1"><c r="Z1"><f t="array" ref="Z1:AA2" aca="1">PrivateFormula()</f><v>1</v></c>{follower}</row>
            <row r="2"><c r="AA2"><v>{value}</v></c></row>
            """);
        var report = WorkbookPackageComparison.Compare(Create("", "123456789"), Create("<c r='AA1'><v>2</v></c>", "3"),
            ["xl/worksheets/sheet1.xml"], default, includeCellChanges: true);
        Assert.True(report.MatchesAllowlist);
        var cells = report.CellChanges!;
        Assert.True(cells.Complete);
        Assert.Equal(1, cells.ComparedSheets);
        Assert.Equal(0, cells.Constants);
        Assert.Equal(0, cells.Formulas);
        Assert.Equal(2, cells.Caches);
        Assert.Equal(0, cells.Styles);
        Assert.Equal(2, cells.Samples.Count);
        Assert.Contains(new WorkbookCellChangeSample("cache", "Data", "AA1"), cells.Samples);
        Assert.Contains(new WorkbookCellChangeSample("cache", "Data", "AA2"), cells.Samples);
        string json = JsonSerializer.Serialize(cells);
        Assert.DoesNotContain("PrivateFormula", json);
        Assert.DoesNotContain("123456789", json);
    }

    [Theory]
    [InlineData("A1:B1", "3", 0)]
    [InlineData("A1", "2", 1)]
    public void CompareCells_ArrayDefinitionAndExtentAffectMemberAddresses(string extent, string text, int constants)
    {
        string Create(string range, string formula) => ArrayFixture(
            $"<row r='1'><c r='A1'><f t='array' ref='{range}'>{formula}</f><v>2</v></c><c r='B1'><v>2</v></c></row>");
        var report = WorkbookPackageComparison.Compare(Create("A1:B1", "2"), Create(extent, text),
            null, default, includeCellChanges: true);
        var cells = report.CellChanges!;
        Assert.True(cells.Complete);
        Assert.Equal(2, cells.Formulas);
        Assert.Equal(constants, cells.Constants);
        Assert.Equal(0, cells.Caches);
        Assert.Contains(new WorkbookCellChangeSample("formula", "Data", "A1"), cells.Samples);
        Assert.Contains(new WorkbookCellChangeSample("formula", "Data", "B1"), cells.Samples);
    }

    [Theory]
    [InlineData("B1", "1", "", "arrayFormula")]
    [InlineData("A1:B0", "1", "", "arrayFormula")]
    [InlineData("A1:B1", " ", "", "arrayFormula")]
    [InlineData("A1:B1", "1", "<c r='B1'><f>2</f></c>", "arrayFormula")]
    [InlineData("A1:B1", "1", "<c r='B1'><f t='array' ref='B1:C1'>2</f></c>", "arrayFormula")]
    [InlineData("A1:XFD1048576", "1", "", "arrayFormulaLimit")]
    [InlineData("A1:A250001", "1", "<c r='B1'><f t='array' ref='B1:B250000'>2</f></c>", "arrayFormulaLimit")]
    public void CompareCells_UnsafeArrayLeavesPackageResultIntact(string extent, string text, string next, string reason)
    {
        string path = ArrayFixture($"<row r='1'><c r='A1'><f t='array' ref='{extent}'>{text}</f></c>{next}</row>");
        var result = WorkbookPackageComparison.Compare(path, path, null, default, includeCellChanges: true);
        Assert.True(result.MatchesAllowlist);
        var cells = result.CellChanges!;
        Assert.True(cells.Unsupported);
        Assert.False(cells.Complete);
        Assert.Equal(reason, cells.ReasonCode);
        Assert.Equal("before", cells.Side);
        Assert.Equal("xl/worksheets/sheet1.xml", cells.Part);
        Assert.Empty(cells.Samples);
    }
}
