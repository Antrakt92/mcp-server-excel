using Sbroenne.ExcelMcp.Core.Commands.Range;
using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

public sealed partial class PersistentServiceRangeDiscoveryTests
{
    private static readonly string[] OverlapAddresses =
        ["$A$1", "$B$1", "$A$2", "$B$2", "$C$2", "$B$3", "$C$3"];

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void GetFormat_MultiAreaAudit_ReadsEachCellOnceInSheetOrder(bool named)
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        RequireSuccess(_commands.SetNumberFormat(batch, sheet, "B2", "0.00%"));
        var (sheetName, address) = OverlappingScope(sheet, named);

        var result = RequireSuccess(_commands.GetFormat(batch, sheetName, address));

        Assert.Equal(sheet, result.SheetName);
        Assert.Equal(7, result.CellCount);
        Assert.Equal(OverlapAddresses, result.Cells.Select(cell => cell.Address));
        Assert.Equal("0.00%", result.Cells[3].Stored?.NumberFormat);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void GetSpillInfo_MultiAreaAudit_ReportsOneSourceAndAllResultsInSheetOrder(bool named)
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        RequireSuccess(_commands.SetFormulas(batch, sheet, "B2", [["=SEQUENCE(2,2)"]]));
        var (sheetName, address) = OverlappingScope(sheet, named);

        var result = RequireSuccess(_commands.GetSpillInfo(batch, sheetName, address));

        Assert.Equal(sheet, result.SheetName);
        Assert.Equal(7, result.CellCount);
        Assert.Equal(OverlapAddresses, result.Cells.Select(cell => cell.Address));
        Assert.All(result.Cells.Take(3), cell => Assert.Equal(SpillCellState.Ordinary, cell.State));
        Assert.Equal(SpillCellState.Source, result.Cells[3].State);
        Assert.All(result.Cells.Skip(4), cell =>
        {
            Assert.Equal(SpillCellState.Result, cell.State);
            Assert.Equal("$B$2", cell.SourceAddress);
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void GetCellProtection_MultiAreaAudit_ReturnsEachAddressOnceWithItsFlags(bool named)
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        RequireSuccess(_commands.SetCellProtection(batch, sheet, "B2", locked: false, formulaHidden: true));
        var (sheetName, address) = OverlappingScope(sheet, named);

        var result = RequireSuccess(_commands.GetCellProtection(batch, sheetName, address));

        Assert.Equal(sheet, result.SheetName);
        var addresses = result.Cells.Select(cell => cell.Address);
        // Excel can enumerate a name's areas in a different order than an explicit union.
        if (named)
            Assert.Equal(OverlapAddresses.Order(StringComparer.Ordinal), addresses.Order(StringComparer.Ordinal));
        else
            Assert.Equal(OverlapAddresses, addresses);
        Assert.All(result.Cells, cell =>
        {
            Assert.Equal(cell.Address != "$B$2", cell.Locked);
            Assert.Equal(cell.Address == "$B$2", cell.FormulaHidden);
        });
    }

    [Theory]
    [InlineData("A1:B2,B2:C3")]
    [InlineData("A1:B2,D5:E6")]
    public async Task GetInfo_MultiAreaAudit_RejectsPartialGeometryAndReadsOneRectangle(string rangeAddress)
    {
        var sheetName = _fixture.CreateTestSheet(_fixture.BatchToken);
        var failure = await _fixture.SendForFailureAsync("range.get-info", new { sheetName, rangeAddress });
        Assert.Equal("InvalidInput", failure.ErrorCategory);
        Assert.Contains("rectangular", failure.ErrorMessage, StringComparison.OrdinalIgnoreCase);

        var result = RequireSuccess(_commands.GetInfo(_fixture.BatchToken, sheetName, "B2:D3"));
        Assert.Equal(sheetName, result.SheetName);
        Assert.Equal("$B$2:$D$3", result.Address);
        Assert.Equal(2, result.RowCount);
        Assert.Equal(3, result.ColumnCount);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task InspectCells_MultiAreaAudit_StillRequiresOneRectangle(bool named)
    {
        var sheet = _fixture.CreateTestSheet(_fixture.BatchToken);
        var (sheetName, rangeAddress) = OverlappingScope(sheet, named);
        var failure = await _fixture.SendForFailureAsync("range.inspect-cells", new { sheetName, rangeAddress });
        Assert.Equal("InvalidInput", failure.ErrorCategory);
        Assert.Contains("rectangular", failure.ErrorMessage, StringComparison.OrdinalIgnoreCase);

        var result = RequireSuccess(_commands.InspectCells(_fixture.BatchToken, sheet, "B2:C3"));
        Assert.Equal(["$B$2", "$C$2", "$B$3", "$C$3"], result.Cells.Select(cell => cell.Address));
    }

    private (string SheetName, string Address) OverlappingScope(string sheet, bool named)
    {
        if (!named)
            return (sheet, "A1:B2,B2:C3");

        var name = $"MultiArea_{Guid.NewGuid():N}";
        _fixture.Send("namedrange.create", new
        {
            name,
            reference = $"='{sheet}'!$A$1:$B$2,'{sheet}'!$B$2:$C$3,'{sheet}'!$A$1:$B$2"
        });
        _fixture.RegisterNamedRangeForCleanup(name);
        return (string.Empty, name);
    }
}
