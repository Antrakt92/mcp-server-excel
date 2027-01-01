using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

public sealed partial class PersistentServicePivotTableTests
{
    [Theory]
    [InlineData(true, true)]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void SetGrandTotals_AppliesRowAndColumnConfiguration(
        bool showRowGrandTotals,
        bool showColumnGrandTotals)
    {
        var batch = _fixture.BatchToken;
        var destinationSheet = _fixture.CreateTestSheet(batch);
        var pivotName = $"Totals_{Guid.NewGuid():N}";
        var createResult = _pivotCommands.CreateFromRange(
            batch,
            _salesSheetName,
            "A1:D6",
            destinationSheet,
            "A1",
            pivotName);
        RequireSuccess(createResult);
        RequireSuccess(_pivotCommands.AddRowField(batch, pivotName, "Product"));
        RequireSuccess(_pivotCommands.AddColumnField(batch, pivotName, "Region"));
        RequireSuccess(_pivotCommands.AddValueField(batch, pivotName, "Sales"));
        RequireSuccess(_pivotCommands.SetGrandTotals(batch, pivotName, !showRowGrandTotals, !showColumnGrandTotals));
        Assert.Equal((!showRowGrandTotals, !showColumnGrandTotals), ReadGrandTotals(destinationSheet, pivotName));

        var setResult = _pivotCommands.SetGrandTotals(
            batch,
            pivotName,
            showRowGrandTotals,
            showColumnGrandTotals);
        RequireSuccess(setResult);

        Assert.Equal(
            (showRowGrandTotals, showColumnGrandTotals),
            ReadGrandTotals(destinationSheet, pivotName));
        AssertGrandTotalCells(pivotName, showRowGrandTotals, showColumnGrandTotals);
    }

    [Fact]
    [Trait("Speed", "Medium")]
    public void GetData_OffsetPivotWithColumnFieldAndReportFilter_KeysTotalsByVisibleRegion()
    {
        var batch = _fixture.BatchToken;
        var pivotName = $"Regions_{Guid.NewGuid():N}";
        RequireSuccess(_commands.SetValues(batch, _salesSheetName, "E1:E6",
            [["Scenario"], ["Actual"], ["Actual"], ["Actual"], ["Actual"], ["Forecast"]]));
        RequireSuccess(_pivotCommands.CreateFromRange(
            batch, _salesSheetName, "A1:E6", _salesSheetName, "H9", pivotName));
        RequireSuccess(_pivotCommands.AddRowField(batch, pivotName, "Product"));
        RequireSuccess(_pivotCommands.AddColumnField(batch, pivotName, "Region"));
        RequireSuccess(_pivotCommands.AddValueField(batch, pivotName, "Sales"));
        RequireSuccess(_pivotCommands.AddFilterField(batch, pivotName, "Scenario"));
        SetRegularReportFilter(pivotName, "Scenario", multiple: false, ["Actual"]);
        RequireSuccess(_pivotCommands.SetGrandTotals(batch, pivotName, false, true));

        var data = RequireSuccess(_pivotCommands.GetData(batch, pivotName));

        Assert.Equal("Scenario", data.Values[0][0]);
        Assert.Equal("Actual", data.Values[0][1]);
        Assert.Equal(["Gadget", "Widget"], data.RowHeaders);
        Assert.Equal(["North", "South"], data.ColumnHeaders);
        Assert.Equal(2, data.GrandTotals.Count);
        RangeReadAssertions.Number(325, data.GrandTotals["North"]);
        RangeReadAssertions.Number(200, data.GrandTotals["South"]);
        AssertOriginalSales();
    }

    [Fact]
    [Trait("Speed", "Medium")]
    public void GetData_OffsetPivotWithNestedAxes_PreservesTotalsForRepeatedProductLabels()
    {
        var batch = _fixture.BatchToken;
        var pivotName = $"Products_{Guid.NewGuid():N}";
        RequireSuccess(_commands.SetValues(batch, _salesSheetName, "E1:F6",
            [
                ["Scenario", "Batch"],
                ["Actual", "First"],
                ["Actual", "First"],
                ["Actual", "First"],
                ["Forecast", "Second"],
                ["Forecast", "Second"]
            ]));
        RequireSuccess(_pivotCommands.CreateFromRange(
            batch, _salesSheetName, "A1:F6", _salesSheetName, "H9", pivotName));
        RequireSuccess(_pivotCommands.AddRowField(batch, pivotName, "Scenario", 1));
        RequireSuccess(_pivotCommands.AddRowField(batch, pivotName, "Batch", 2));
        RequireSuccess(_pivotCommands.AddColumnField(batch, pivotName, "Region", 1));
        RequireSuccess(_pivotCommands.AddColumnField(batch, pivotName, "Product", 2));
        RequireSuccess(_pivotCommands.AddValueField(batch, pivotName, "Sales"));
        RequireSuccess(_pivotCommands.SetLayout(batch, pivotName, 1));
        RequireSuccess(_pivotCommands.SetSubtotals(batch, pivotName, "Scenario", false));
        RequireSuccess(_pivotCommands.SetSubtotals(batch, pivotName, "Region", false));
        RequireSuccess(_pivotCommands.SetGrandTotals(batch, pivotName, false, true));

        var data = RequireSuccess(_pivotCommands.GetData(batch, pivotName));

        Assert.Equal(["Actual", "Forecast"], data.RowHeaders);
        Assert.Equal("First", data.Values[^3][1]);
        Assert.Equal("Second", data.Values[^2][1]);
        Assert.Equal(new object?[] { "Gadget", "Widget", "Gadget", "Widget" }, data.Values[^4].Skip(2));
        double[] expectedTotals = [75, 250, 200, 125];
        Assert.Equal(expectedTotals.Length, data.ColumnHeaders.Count);
        Assert.Equal(expectedTotals.Length, data.GrandTotals.Count);
        for (int index = 0; index < expectedTotals.Length; index++)
        {
            string key = data.ColumnHeaders[index];
            Assert.False(string.IsNullOrWhiteSpace(key));
            RangeReadAssertions.Number(expectedTotals[index], data.Values[^1][index + 2]);
            RangeReadAssertions.Number(expectedTotals[index], data.GrandTotals[key]);
        }
        AssertOriginalSales();
    }

    [Fact]
    public async Task SetGrandTotals_RoundTrip_PersistsConfiguration()
    {
        var batch = _fixture.BatchToken;
        var destinationSheet = _fixture.CreateTestSheet(batch);
        var createResult = _pivotCommands.CreateFromRange(
            batch,
            _salesSheetName,
            "A1:D6",
            destinationSheet,
            "A1",
            "TestPivot");
        RequireSuccess(createResult);
        RequireSuccess(_pivotCommands.AddRowField(batch, "TestPivot", "Product"));
        RequireSuccess(_pivotCommands.AddColumnField(batch, "TestPivot", "Region"));
        RequireSuccess(_pivotCommands.AddValueField(batch, "TestPivot", "Sales"));

        var setResult = _pivotCommands.SetGrandTotals(
                batch,
                "TestPivot",
                true,
                false);
        RequireSuccess(setResult);

        await _fixture.SaveAndReopenAsync();

        var readResult = _pivotCommands.Read(_fixture.BatchToken, "TestPivot");
        RequireSuccess(readResult);
        Assert.Equal(
            (true, false),
            ReadGrandTotals(destinationSheet, "TestPivot"));
        RequireSuccess(readResult);
        AssertGrandTotalCells("TestPivot", true, false);
    }

    private (bool Row, bool Column) ReadGrandTotals(
        string sheetName,
        string pivotName) =>
        ReadNativePivot(sheetName, pivotName, pivot => (pivot.RowGrand, pivot.ColumnGrand));

    private void AssertGrandTotalCells(string pivotName, bool rowGrand, bool columnGrand)
    {
        var data = RequireSuccess(_pivotCommands.GetData(_fixture.BatchToken, pivotName));
        var values = data.Values;
        Assert.Equal(columnGrand ? 5 : 4, values.Count);
        Assert.All(values, row => Assert.Equal(rowGrand ? 4 : 3, row.Count));
        Assert.Equal("North", values[1][1]);
        Assert.Equal("South", values[1][2]);
        Assert.Equal("Gadget", values[2][0]);
        Assert.Equal("Widget", values[3][0]);
        Assert.Equal(["Gadget", "Widget"], data.RowHeaders);
        Assert.Equal(values[1].Skip(1).Select(value => Assert.IsType<string>(value)), data.ColumnHeaders);
        Assert.Equal(75d, Convert.ToDouble(values[2][1], System.Globalization.CultureInfo.InvariantCulture));
        Assert.Equal(200d, Convert.ToDouble(values[2][2], System.Globalization.CultureInfo.InvariantCulture));
        Assert.Equal(250d, Convert.ToDouble(values[3][1], System.Globalization.CultureInfo.InvariantCulture));
        Assert.Equal(125d, Convert.ToDouble(values[3][2], System.Globalization.CultureInfo.InvariantCulture));
        if (rowGrand)
        {
            Assert.Equal(275d, Convert.ToDouble(values[2][3], System.Globalization.CultureInfo.InvariantCulture));
            Assert.Equal(375d, Convert.ToDouble(values[3][3], System.Globalization.CultureInfo.InvariantCulture));
        }
        if (columnGrand)
        {
            Assert.Equal(325d, Convert.ToDouble(values[4][1], System.Globalization.CultureInfo.InvariantCulture));
            Assert.Equal(325d, Convert.ToDouble(values[4][2], System.Globalization.CultureInfo.InvariantCulture));
            Assert.Equal(data.ColumnHeaders.Count, data.GrandTotals.Count);
            Assert.Equal(values[4][1], data.GrandTotals["North"]);
            Assert.Equal(values[4][2], data.GrandTotals["South"]);
            if (rowGrand)
            {
                Assert.Equal(650d, Convert.ToDouble(values[4][3], System.Globalization.CultureInfo.InvariantCulture));
                Assert.Equal(values[4][3], data.GrandTotals[Assert.IsType<string>(values[1][3])]);
            }
        }
        else
        {
            Assert.Empty(data.GrandTotals);
        }
        AssertOriginalSales();
    }
}
