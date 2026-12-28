using System.Globalization;
using System.Text.Json;
using Sbroenne.ExcelMcp.ComInterop;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Service.Tests;

public sealed partial class PersistentServiceTablePreflightTests
{
    [Theory]
    [InlineData("""[["North","One",500,"2025-04-01"],["East","Two",1e309,"2025-04-02"]]""", false, "must use finite numbers")]
    [InlineData("""[["North","One",500,"2025-04-01"],null]""", false, "rows[1] must be an array of cells")]
    [InlineData("""[["North","One",500,"2025-04-01"]]""", true, "Provide either rows or rowsFile, not both")]
    public async Task Append_MatrixInputRejected_PreservesTableAndNeighbor(
        string matrixJson, bool includeFile, string expectedError)
    {
        var batch = _fixture.BatchToken;
        SetValues(batch, "E7", [["Outside table"]]);
        Assert.Equal("Outside table",
            RequireSuccess(_rangeCommands.GetValues(batch, "Sales", "E7")).Values[0][0]);
        var before = GetSourceState("Sales", "A1:E8");
        var calculation = _fixture.ExecuteRawVerification((context, _) => context.App.Calculation);

        using var matrix = JsonDocument.Parse(matrixJson);
        var rowsFile = includeFile
            ? _fixture.CreateInputFile(".json", """[["South","From file",700,"2025-04-03"]]""")
            : null;
        var failure = await _fixture.SendForFailureAsync("table.append", new
        {
            tableName = "SalesTable",
            rows = matrix.RootElement,
            rowsFile
        });

        Assert.Equal("InvalidInput", failure.ErrorCategory);
        Assert.Contains(expectedError, failure.ErrorMessage, StringComparison.Ordinal);
        AssertPreflightPreserved(before, "A1:E8");
        Assert.Equal(calculation, _fixture.ExecuteRawVerification((context, _) => context.App.Calculation));
    }

    [Fact]
    public void Append_WithTotals_PreservesTotalsAndAddsEveryRow()
    {
        var batch = _fixture.BatchToken;
        RequireSuccess(_tableCommands.SetColumnTotal(batch, "SalesTable", "Amount", "sum"));
        RequireSuccess(_rangeCommands.SetValues(batch, "Sales", "A6", [["Fiscal totals"]],
            overwritePolicy: Sbroenne.ExcelMcp.Core.Commands.Range.OverwritePolicy.Allow));
        SetValues(batch, "E7", [["Outside table"]]);
        RequireSuccess(_rangeCommands.SetFormulas(batch, "Sales", "B9", [["=100+23"]]));
        var totalsFormula = RequireSuccess(_rangeCommands.GetFormulas(batch, "Sales", "C6")).Formulas[0][0];
        Assert.StartsWith("=", totalsFormula, StringComparison.Ordinal);

        RequireSuccess(_tableCommands.Append(batch, "SalesTable",
            [["North", "One", 500, "2025-04-01"], ["East", "Two", 600, "2025-04-02"]]));

        var table = RequireSuccess(_tableCommands.Read(batch, "SalesTable")).Table;
        Assert.NotNull(table);
        Assert.True(table.ShowTotals);
        Assert.Equal(6, table.RowCount);
        var values = RequireSuccess(_rangeCommands.GetValues(batch, "Sales", "A6:E8")).Values;
        Assert.Equal("One", values[0][1]);
        Assert.Equal("Two", values[1][1]);
        Assert.Equal("Outside table", values[1][4]);
        Assert.Equal("Fiscal totals", values[2][0]);
        Assert.Equal(1900, Convert.ToInt32(values[2][2], CultureInfo.InvariantCulture));
        Assert.Equal(totalsFormula, RequireSuccess(_rangeCommands.GetFormulas(batch, "Sales", "C8")).Formulas[0][0]);
        Assert.Equal("=100+23", RequireSuccess(_rangeCommands.GetFormulas(batch, "Sales", "B9")).Formulas[0][0]);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Append_WhenExpansionIsOccupied_RejectsWithoutChangingCells(bool formulaBlank)
    {
        var batch = _fixture.BatchToken;
        if (formulaBlank)
            RequireSuccess(_rangeCommands.SetFormulas(batch, "Sales", "B7", [["=\"\""]]));
        else
            SetValues(batch, "B7", [["Keep neighboring data"]]);
        var before = GetSourceState("Sales", "A1:E8");
        var calculation = _fixture.ExecuteRawVerification((context, _) => context.App.Calculation);

        var response = await _fixture.SendForFailureAsync("table.append", new
        {
            tableName = "SalesTable",
            rows = new object[][] { ["North", "One", 500, "2025-04-01"], ["East", "Two", 600, "2025-04-02"] }
        });

        Assert.Contains("occupied", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
        AssertPreflightPreserved(before, "A1:E8");
        Assert.Equal(calculation, _fixture.ExecuteRawVerification((context, _) => context.App.Calculation));
    }

    [Fact]
    public async Task Append_BeyondWorksheetEdge_LeavesTheLastRowEmpty()
    {
        var batch = _fixture.BatchToken;
        SetValues(batch, "A1048574:B1048575", [["Item", "Value"], ["Original", 1]]);
        RequireSuccess(_tableCommands.Create(batch, "Sales", "BottomTable", "A1048574:B1048575", true));
        var before = GetSourceState("Sales", "A1048574:B1048576");

        var response = await _fixture.SendForFailureAsync("table.append", new
        {
            tableName = "BottomTable",
            rows = new object[][] { ["First", 2], ["Second", 3] }
        });

        var after = GetSourceState("Sales", "A1048574:B1048576");
        Assert.Equal(before.Formulas.Cast<object>(), after.Formulas.Cast<object>());
        Assert.Equal(before.Formats, after.Formats);
        Assert.Contains("worksheet", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(1, RequireSuccess(_tableCommands.Read(batch, "BottomTable")).Table!.RowCount);
    }

    private void CreateEmptyAppendTable()
    {
        var batch = _fixture.BatchToken;
        SetValues(batch, "F1:G2", [["Item", "Value"], ["Remove", 1]]);
        RequireSuccess(_tableCommands.Create(batch, "Sales", "EmptyAppend", "F1:G2", true));
        _fixture.ExecuteRawVerification((context, _) =>
        {
            Excel.Worksheet? sheet = null;
            Excel.ListObjects? tables = null;
            Excel.ListObject? table = null;
            Excel.ListRows? rows = null;
            Excel.ListRow? row = null;
            try
            {
                sheet = ComUtilities.FindSheet(context.Book, "Sales");
                Assert.NotNull(sheet);
                tables = sheet.ListObjects;
                table = tables["EmptyAppend"];
                rows = table.ListRows;
                row = rows[1];
                row.Delete();
                Assert.Equal(0, rows.Count);
            }
            finally
            {
                ComUtilities.Release(ref row);
                ComUtilities.Release(ref rows);
                ComUtilities.Release(ref table);
                ComUtilities.Release(ref tables);
                ComUtilities.Release(ref sheet);
            }
        });
    }

    [Fact]
    public void Append_EmptyTable_AddsRowsWithoutMovingOutsideCells()
    {
        var batch = _fixture.BatchToken;
        CreateEmptyAppendTable();
        RequireSuccess(_rangeCommands.SetFormulas(batch, "Sales", "F4", [["=100+23"]]));
        Assert.Equal(2, RequireSuccess(_tableCommands.Read(batch, "EmptyAppend")).Table!.Columns.Count);

        RequireSuccess(_tableCommands.Append(batch, "EmptyAppend", [["First", 10], ["Second", 20]]));

        var result = RequireSuccess(_tableCommands.GetData(batch, "EmptyAppend"));
        Assert.Equal(["Item", "Value"], result.Headers);
        Assert.Equal(2, result.RowCount);
        Assert.Equal("First", result.Data[0][0]);
        Assert.Equal("Second", result.Data[1][0]);
        Assert.Equal(10, Convert.ToInt32(result.Data[0][1], CultureInfo.InvariantCulture));
        Assert.Equal(20, Convert.ToInt32(result.Data[1][1], CultureInfo.InvariantCulture));
        Assert.Equal("=100+23", RequireSuccess(_rangeCommands.GetFormulas(batch, "Sales", "F4")).Formulas[0][0]);
    }

    [Fact]
    public async Task Append_FirstRowRejectsTextFormatAndAcceptsFormulaAfterCorrection()
    {
        var batch = _fixture.BatchToken;
        CreateEmptyAppendTable();
        RequireSuccess(_rangeCommands.SetNumberFormat(batch, "Sales", "G2", "@"));
        List<List<object?>> rows = [[7, "=F2*2"]];
        var failure = await _fixture.SendForFailureAsync("table.append", new { tableName = "EmptyAppend", rows });
        Assert.Contains("G2", failure.ErrorMessage, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(0, RequireSuccess(_tableCommands.Read(batch, "EmptyAppend")).Table!.RowCount);
        Assert.All(RequireSuccess(_rangeCommands.GetValues(batch, "Sales", "F2:G2")).Values.Single(), Assert.Null);

        RequireSuccess(_rangeCommands.SetNumberFormat(batch, "Sales", "G2", "General"));
        RequireSuccess(_tableCommands.Append(batch, "EmptyAppend", rows));
        var cell = RequireSuccess(_rangeCommands.GetFormulas(batch, "Sales", "G2"));
        Assert.Equal("=F2*2", cell.Formulas[0][0]);
        Assert.Equal(14d, Convert.ToDouble(cell.Values[0][0], CultureInfo.InvariantCulture));
    }

    [Fact]
    public async Task Append_WithTotalsRejectsTextAfterResizeAndKeepsTotal()
    {
        var batch = _fixture.BatchToken;
        RequireSuccess(_tableCommands.SetColumnTotal(batch, "SalesTable", "Amount", "sum"));
        RequireSuccess(_rangeCommands.SetNumberFormat(batch, "Sales", "B2:B7", "@"));
        var total = RequireSuccess(_rangeCommands.GetFormulas(batch, "Sales", "C6"));
        var failure = await _fixture.SendForFailureAsync("table.append", new
        {
            tableName = "SalesTable",
            rows = new object?[][] { ["North", "2024-02-29", 500, null] }
        });
        Assert.Contains("B6", failure.ErrorMessage, StringComparison.OrdinalIgnoreCase);
        using var state = JsonDocument.Parse(failure.PartialState!);
        Assert.False(state.RootElement.GetProperty("append").GetProperty("valueWriteAttempted").GetBoolean());
        var moved = RequireSuccess(_rangeCommands.GetFormulas(batch, "Sales", "C7"));
        Assert.NotEmpty(total.Formulas[0][0]);
        Assert.Equal(total.Formulas[0][0], moved.Formulas[0][0]);
        Assert.Equal(total.Values[0][0], moved.Values[0][0]);
        Assert.All(RequireSuccess(_rangeCommands.GetValues(batch, "Sales", "A6:D6")).Values.Single(), Assert.Null);
    }

    [Theory]
    [InlineData("=C7*2")]
    [InlineData("2024-02-29")]
    public async Task Append_TextDestinationRejectsTypedInputBeforeExpansionAndAllowsLiteralRetry(string input)
    {
        var batch = _fixture.BatchToken;
        // Cover both the existing column and the blank expansion area so inheriting
        // the table format or retaining the worksheet format gives the same conflict.
        RequireSuccess(_rangeCommands.SetNumberFormat(batch, "Sales", "B2:B7", "@"));
        var before = GetSourceState("Sales", "A1:D7");
        List<List<object?>> rows = [["North", "First", 500, null], ["East", input, 600, null]];

        var failure = await _fixture.SendForFailureAsync("table.append", new { tableName = "SalesTable", rows });

        Assert.Equal("InvalidInput", failure.ErrorCategory);
        Assert.Contains("Text format", failure.ErrorMessage, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("B7", failure.ErrorMessage, StringComparison.OrdinalIgnoreCase);
        AssertPreflightPreserved(before, "A1:D7");

        RequireSuccess(_tableCommands.Append(batch, "SalesTable", rows, literalText: true));
        var table = RequireSuccess(_tableCommands.Read(batch, "SalesTable")).Table;
        Assert.NotNull(table);
        Assert.Equal("$A$1:$D$7", table.Range);
        Assert.Equal(6, table.RowCount);
        var actual = RequireSuccess(_rangeCommands.GetFormulas(batch, "Sales", "A6:D7"));
        Assert.All(actual.Formulas.SelectMany(row => row), formula => Assert.Empty(formula));
        Assert.Equal(["North", "East"], actual.Values.Select(row => Assert.IsType<string>(row[0])));
        Assert.Equal(["First", input], actual.Values.Select(row => Assert.IsType<string>(row[1])));
        Assert.Equal([500d, 600d], actual.Values.Select(row => Convert.ToDouble(row[2], CultureInfo.InvariantCulture)));
        Assert.All(actual.Values, row => Assert.Null(row[3]));
    }

    [Fact]
    public async Task Append_InheritedTextFormatReportsExpansionWithoutWritingValues()
    {
        var batch = _fixture.BatchToken;
        SetValues(batch, "F1:G2", [["Units", "Result"], [1, "x"]]);
        RequireSuccess(_tableCommands.Create(batch, "Sales", "InheritedText", "F1:G2", true));
        RequireSuccess(_rangeCommands.SetNumberFormat(batch, "Sales", "G2", "@"));

        var failure = await _fixture.SendForFailureAsync("table.append", new
        {
            tableName = "InheritedText",
            rows = new object[][] { [7, "=F3*2"], [9, "2024-02-29"] }
        });

        Assert.Contains("G3", failure.ErrorMessage, StringComparison.OrdinalIgnoreCase);
        using var state = JsonDocument.Parse(failure.PartialState!);
        Assert.Equal("partially-applied", state.RootElement.GetProperty("outcome").GetString());
        var append = state.RootElement.GetProperty("append");
        Assert.True(append.GetProperty("expansionVerified").GetBoolean());
        Assert.False(append.GetProperty("valueWriteAttempted").GetBoolean());
        Assert.Equal(1, append.GetProperty("originalRowCount").GetInt32());
        Assert.Equal(3, append.GetProperty("expectedRowCount").GetInt32());
        Assert.Equal("$F$1:$G$4", RequireSuccess(_tableCommands.Read(batch, "InheritedText")).Table!.Range);
        var cells = RequireSuccess(_rangeCommands.GetFormulas(batch, "Sales", "F3:G4"));
        Assert.Equal(2, cells.Values.Count);
        Assert.All(cells.Values, row => Assert.Collection(row, Assert.Null, Assert.Null));
        Assert.All(cells.Formulas.SelectMany(row => row), formula => Assert.Empty(formula));
    }

    [Fact]
    public void Append_LiteralTextDoesNotCreateFormulasOrCoerceStrings()
    {
        var batch = _fixture.BatchToken;
        SetValues(batch, "F1:I1", [["Formula text", "Quoted", "Code", "Amount"]]);
        RequireSuccess(_tableCommands.Create(batch, "Sales", "LiteralAppend", "F1:I1", true));
        SetValues(batch, "F3", [["Below table"]]);

        RequireSuccess(_tableCommands.Append(batch, "LiteralAppend",
            [["=1+2", "'literal", "00008", 17]], literalText: true));
        Assert.Equal(1, RequireSuccess(_tableCommands.GetData(batch, "LiteralAppend")).RowCount);

        var result = RequireSuccess(_rangeCommands.GetFormulas(batch, "Sales", "F2:I2"));
        Assert.All(Assert.Single(result.Formulas), formula => Assert.Empty(formula));
        var values = Assert.Single(result.Values);
        Assert.Equal(new object?[] { "=1+2", "'literal", "00008" }, values.Take(3));
        Assert.Equal(17d, Convert.ToDouble(values[3], CultureInfo.InvariantCulture));
        Assert.Equal("Below table", RequireSuccess(_rangeCommands.GetValues(batch, "Sales", "F3")).Values[0][0]);
    }

    [Fact]
    public void Append_PreservesExistingCalculatedColumnAndWritesRequestedFormula()
    {
        var batch = _fixture.BatchToken;
        SetValues(batch, "F1:G3", [["Units", "DoubleUnits"], [3, null], [5, null]]);
        RequireSuccess(_tableCommands.Create(batch, "Sales", "CalculatedAppend", "F1:G3", true));
        const string formula = "=[@Units]*2";
        RequireSuccess(_rangeCommands.SetFormulas(batch, "Sales", "G2:G3", [[formula], [formula]]));

        RequireSuccess(_tableCommands.Append(batch, "CalculatedAppend", [[7, formula], [11, null]]));

        var actual = RequireSuccess(_rangeCommands.GetFormulas(batch, "Sales", "G2:G5"));
        Assert.Equal([formula, formula, formula, string.Empty], actual.Formulas.Select(row => row[0]));
        Assert.Equal([6, 10, 14, null], actual.Values.Select(row =>
            row[0] is null ? (int?)null : Convert.ToInt32(row[0], CultureInfo.InvariantCulture)));
    }
}
