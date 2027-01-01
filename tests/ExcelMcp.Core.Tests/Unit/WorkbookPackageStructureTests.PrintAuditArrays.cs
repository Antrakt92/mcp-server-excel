using Sbroenne.ExcelMcp.Core.Utilities;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

public sealed partial class WorkbookPackageStructureTests
{
    [Theory]
    [InlineData("", 1, "unknown")]
    [InlineData("<row r='2'><c r='A2'/></row>", 1, "unknown")]
    [InlineData("<row r='2' hidden='1'/>", 1, "noVisibleErrors")]
    [InlineData("<row r='2'><c r='A2'><v>2</v></c></row>", 0, "noVisibleErrors")]
    [InlineData("<row r='2'><c r='A2' t='e'><v>#DIV/0!</v></c></row>", 0, "visibleErrors")]
    public void AuditPrint_ArrayMemberInheritsOutOfScopeAnchor(string secondRow, int missing, string status)
    {
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
              <row r="1"><c r="A1"><f t="array" ref="A1:A2">ROW(Other!A1:A2)</f><v>1</v></c></row>
              {secondRow}
            </sheetData></worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);
        foreach (bool summary in new[] { false, true })
        {
            var result = WorkbookPackageComparison.AuditPrint(path, "Data", "A2", default, summary);
            Assert.True(result.ScanComplete);
            Assert.Equal(status, result.PrintAreaStatus);
            var audit = Assert.Single(result.Sheets);
            Assert.Equal(1, audit.FormulaCount);
            Assert.Equal(missing, audit.MissingCaches);
            if (summary)
                Assert.Empty(audit.Cells);
            else
            {
                var cell = Assert.Single(audit.Cells);
                Assert.Equal("A2", cell.Address);
                Assert.Equal("array", cell.FormulaKind);
                Assert.True(cell.DirectSheetReference);
            }
        }
    }

    [Fact]
    public void AuditPrint_InterleavesMissingMembersWithPhysicalCellsAndHiddenRows()
    {
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
              <row r="1" hidden="1">
                <c r="A1"><f t="array" ref="A1:B3">IF(FALSE,#REF!,1)</f><v>1</v></c>
                <c r="C1"><f t="array" ref="C1:C3">2</f><v>2</v></c>
              </row>
              <row r="3"><c r="B3"><v>1</v></c><c r="C3"><v>2</v></c></row>
            </sheetData></worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);
        var result = WorkbookPackageComparison.AuditPrint(path, "Data", "A1:C3", default);
        var audit = Assert.Single(result.Sheets);
        Assert.True(result.ScanComplete);
        Assert.Equal("unknown", result.PrintAreaStatus);
        Assert.Equal(9, audit.FormulaCount);
        Assert.Equal(5, audit.MissingCaches);
        Assert.Equal(6, audit.BrokenReferenceCells);
        Assert.Equal(["A1", "B1", "C1", "A2", "B2", "C2", "A3", "B3", "C3"], audit.Cells.Select(cell => cell.Address));
        Assert.Equal(["A1", "B1", "C1"], audit.Cells.Where(cell => cell.HiddenRow).Select(cell => cell.Address));
    }

    [Theory]
    [InlineData("A1:XFD1048576", "", "arrayFormulaLimit")]
    [InlineData("B1:C1", "", "arrayFormula")]
    [InlineData("A1:B1", "<c r='B1'><f>2</f><v>2</v></c>", "arrayFormula")]
    [InlineData("A1:B1", "<c r='B1'><f t='array' ref='B1:C1'>2</f><v>2</v></c><c r='C1'><v>2</v></c>", "arrayFormula", "C1")]
    public void AuditPrint_UnverifiedArrayCannotCertifyCoverage(string range, string other, string reason, string selected = "B1")
    {
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
              <row r="1"><c r="A1"><f t="array" ref="{range}">1</f><v>1</v></c>{other}</row>
            </sheetData></worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);
        var result = WorkbookPackageComparison.AuditPrint(path, "Data", selected, default);
        Assert.False(result.ScanComplete);
        Assert.Equal("unknown", result.PrintAreaStatus);
        Assert.Contains(reason, result.ReasonCodes);
    }
}
