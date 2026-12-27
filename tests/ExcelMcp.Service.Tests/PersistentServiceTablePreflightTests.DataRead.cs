using Sbroenne.ExcelMcp.Core.Commands.Range;
using Sbroenne.ExcelMcp.Core.Models;
using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

public sealed partial class PersistentServiceTablePreflightTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void GetData_BlankSingletonKeepsTheExistingRow(bool visibleOnly)
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        RequireSuccess(_rangeCommands.SetValues(batch, sheet, "A1:A2", [["Item"], ["Clear me"]]));
        RequireSuccess(_tableCommands.Create(batch, sheet, "BlankSingleton", "A1:A2", true));
        RequireSuccess(_rangeCommands.ClearContents(batch, sheet, "A2"));
        Assert.Equal(1, RequireSuccess(_tableCommands.Read(batch, "BlankSingleton")).Table!.RowCount);

        var result = RequireSuccess(_tableCommands.GetData(batch, "BlankSingleton", visibleOnly));

        Assert.Equal(["Item"], result.Headers);
        Assert.Equal(1, result.ColumnCount);
        Assert.Equal(1, result.RowCount);
        Assert.Null(Assert.Single(Assert.Single(result.Data)));
        Assert.Empty(result.CellErrors);
    }

    [Fact]
    public void GetData_DistinguishesNativeErrorsFromNumericErrorCodes()
    {
        const int number = -2146826281;
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        RequireSuccess(_rangeCommands.SetValues(batch, sheet, "D8:F9",
            [["Number", "Formula", "Text"], [number, null, "'#DIV/0!"]]));
        RequireSuccess(_tableCommands.Create(batch, sheet, "TypedErrorTable", "D8:F9", true));
        RequireSuccess(_rangeCommands.SetFormulas(batch, sheet, "E9", [["=1/0"]]));

        var result = RequireSuccess(_tableCommands.GetData(batch, "TypedErrorTable"));

        var row = Assert.Single(result.Data);
        Assert.Equal(3, row.Count);
        RangeReadAssertions.Number(number, row[0]);
        Assert.Equal("#DIV/0!", row[1]);
        Assert.Equal("#DIV/0!", row[2]);
        Assert.Equal(new TableDataCellError(1, 2, sheet, "$E$9", number, "#DIV/0!"), Assert.Single(result.CellErrors));
    }

    [Fact]
    public void GetData_VisibleErrorsUseOutputIndicesAndOriginalCellsAcrossTiles()
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        List<List<object?>> rows = [["Item", "Status"]];
        for (int item = 1; item <= 502; item++)
        {
            rows.Add([item, item switch
            {
                1 => "'#N/A",
                2 => "=1/0",
                501 => "=NA()",
                _ => "ok"
            }]);
        }
        RequireSuccess(_rangeCommands.SetValues(batch, sheet, "Z8:AA510", rows));
        RequireSuccess(_tableCommands.Create(batch, sheet, "TiledErrors", "Z8:AA510", true));
        RequireSuccess(_rangeCommands.SetVisibility(batch, sheet, "Z10:Z508", VisibilityAxis.Rows, hidden: true));

        var all = RequireSuccess(_tableCommands.GetData(batch, "TiledErrors"));
        var visible = RequireSuccess(_tableCommands.GetData(batch, "TiledErrors", visibleOnly: true));

        Assert.Equal(502, all.RowCount);
        Assert.Collection(all.CellErrors,
            error => Assert.Equal(new TableDataCellError(2, 2, sheet, "$AA$10", -2146826281, "#DIV/0!"), error),
            error => Assert.Equal(new TableDataCellError(501, 2, sheet, "$AA$509", -2146826246, "#N/A"), error));
        Assert.Equal(3, visible.RowCount);
        Assert.Equal(["#N/A", "#N/A", "ok"], visible.Data.Select(row => Assert.IsType<string>(row[1])));
        Assert.Equal(new TableDataCellError(2, 2, sheet, "$AA$509", -2146826246, "#N/A"), Assert.Single(visible.CellErrors));
    }

    [Fact]
    public async Task GetData_ErrorDetailsShareTheResponseBudgetWithData()
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        const string tableName = "BudgetErrors";
        string payload = new('x', 720);
        List<List<object?>> rows = [["Payload", "Status"]];
        rows.AddRange(Enumerable.Range(1, 300).Select(_ => new List<object?> { payload, "'#N/A" }));
        RequireSuccess(_rangeCommands.SetValues(batch, sheet, "A1:B301", rows));
        RequireSuccess(_tableCommands.Create(batch, sheet, tableName, "A1:B301", true));
        var literal = RequireSuccess(_tableCommands.GetData(batch, tableName));
        Assert.Empty(literal.CellErrors);
        Assert.Equal(300, literal.RowCount);
        Assert.All(literal.Data, row => Assert.Equal("#N/A", row[1]));

        // The displayed values stay identical. Only the new error details push the result over the limit.
        var formulas = Enumerable.Range(1, 300).Select(_ => new List<object?> { "=NA()" }).ToList();
        RequireSuccess(_rangeCommands.SetFormulas(batch, sheet, "B2:B301", formulas, overwritePolicy: OverwritePolicy.Allow));
        var failure = await _fixture.SendForFailureAsync("table.get-data", new { tableName });
        Assert.Equal("InvalidInput", failure.ErrorCategory);
        Assert.Contains("4 MiB response byte budget", failure.ErrorMessage, StringComparison.Ordinal);
        Assert.Null(failure.Result);

        RequireSuccess(_rangeCommands.SetVisibility(batch, sheet, "B3:B301", VisibilityAxis.Rows, hidden: true));
        var visible = RequireSuccess(_tableCommands.GetData(batch, tableName, visibleOnly: true));
        Assert.Equal("#N/A", Assert.Single(visible.Data)[1]);
        Assert.Equal(new TableDataCellError(1, 2, sheet, "$B$2", -2146826246, "#N/A"), Assert.Single(visible.CellErrors));
    }

    [Fact]
    public void GetData_MultiTileTablePreservesVisibleRowsAndColumnOrder()
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        List<List<object?>> rows = [["Item", "Even"]];
        rows.AddRange(Enumerable.Range(1, 1001).Select(index => new List<object?> { index, index % 2 == 0 }));
        RequireSuccess(_rangeCommands.SetValues(batch, sheet, "A1:B1002", rows));
        RequireSuccess(_tableCommands.Create(batch, sheet, "TiledRead", "A1:B1002", true));
        RequireSuccess(_rangeCommands.SetVisibility(batch, sheet, "A502:A1001", VisibilityAxis.Rows, hidden: true));

        var all = RequireSuccess(_tableCommands.GetData(batch, "TiledRead"));
        var visible = RequireSuccess(_tableCommands.GetData(batch, "TiledRead", visibleOnly: true));

        Assert.Equal(["Item", "Even"], visible.Headers);
        Assert.Equal(1001, all.RowCount);
        Assert.Equal(501, visible.RowCount);
        Assert.Equal(all.Data.Take(500).SelectMany(row => row).Concat(all.Data[^1]), visible.Data.SelectMany(row => row));
        RangeReadAssertions.Number(500, visible.Data[499][0]);
        Assert.True(Assert.IsType<bool>(visible.Data[499][1]));
        RangeReadAssertions.Number(1001, visible.Data[500][0]);
        Assert.False(Assert.IsType<bool>(visible.Data[500][1]));
    }

    [Theory]
    [InlineData(null, 4)]
    [InlineData("A3", 3)]
    [InlineData("A2:A5", 0)]
    public void GetData_VisibleRowsStillIncludeHiddenColumns(string? hiddenRows, int expectedCount)
    {
        var batch = _fixture.BatchToken;
        var before = RequireSuccess(_tableCommands.GetData(batch, "SalesTable", visibleOnly: false));
        RequireSuccess(_rangeCommands.SetVisibility(batch, "Sales", "B1", VisibilityAxis.Columns, hidden: true));
        if (hiddenRows is not null)
            RequireSuccess(_rangeCommands.SetVisibility(batch, "Sales", hiddenRows, VisibilityAxis.Rows, hidden: true));

        var visible = RequireSuccess(_tableCommands.GetData(batch, "SalesTable", visibleOnly: true));
        var all = RequireSuccess(_tableCommands.GetData(batch, "SalesTable", visibleOnly: false));

        Assert.Equal(expectedCount, visible.RowCount);
        Assert.Equal(before.Headers, visible.Headers);
        Assert.Equal(4, visible.ColumnCount);
        var expected = hiddenRows switch
        {
            null => before.Data,
            "A3" => before.Data.Where((_, index) => index != 1).ToList(),
            _ => []
        };
        Assert.Equal(expected.SelectMany(row => row), visible.Data.SelectMany(row => row));
        Assert.Equal(before.Data.SelectMany(row => row), all.Data.SelectMany(row => row));
    }

    [Fact]
    public void GetData_VisibleOffsetRowsStillIncludeEveryHiddenTableColumn()
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        RequireSuccess(_rangeCommands.SetValues(batch, sheet, "D8:E12",
            [["Item", "Tag"], ["First", "A"], ["Second", "B"], ["Third", "C"], ["Fourth", "D"]]));
        RequireSuccess(_tableCommands.Create(batch, sheet, "OffsetVisibility", "D8:E12", true));
        RequireSuccess(_rangeCommands.SetVisibility(batch, sheet, "D8:E8", VisibilityAxis.Columns, hidden: true));
        RequireSuccess(_rangeCommands.SetVisibility(batch, sheet, "D9", VisibilityAxis.Rows, hidden: true));
        RequireSuccess(_rangeCommands.SetVisibility(batch, sheet, "D11", VisibilityAxis.Rows, hidden: true));

        var visible = RequireSuccess(_tableCommands.GetData(batch, "OffsetVisibility", visibleOnly: true));

        Assert.Equal(["Item", "Tag"], visible.Headers);
        Assert.Equal(2, visible.ColumnCount);
        Assert.Equal(2, visible.RowCount);
        Assert.Collection(visible.Data,
            row => Assert.Equal(["Second", "B"], row),
            row => Assert.Equal(["Fourth", "D"], row));
    }
}
