using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

[Collection("ServiceWorkflow")]
[Trait("Category", "Integration")]
[Trait("Layer", "Service")]
[Trait("Feature", "Range")]
[Trait("RequiresExcel", "true")]
public sealed class PersistentServiceRangeValidationBoundaryTests(
    PersistentServiceWorkbookFixture fixture) :
    PersistentServiceWorkbookTestBase(fixture),
    IClassFixture<PersistentServiceWorkbookFixture>
{
    [Fact]
    public void ValidateFormulas_FullRowUsesNativeCoordinatesAndLeavesCellsUntouched()
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        RequireSuccess(_commands.SetValues(batch, sheet, "XFD15", [["guard"]]));
        var row = Enumerable.Repeat<object?>(7, 16_384).ToList();

        var valid = RequireSuccess(_commands.ValidateFormulas(batch, sheet, "15:15", [row]));
        Assert.True(valid.IsValid);
        Assert.Equal((16_384, 16_384, 0), (valid.FormulaCount, valid.ValidCount, valid.ErrorCount));
        Assert.Null(valid.Errors);

        row[^1] = "=MissingSheet!B8";
        var invalid = RequireSuccess(_commands.ValidateFormulas(batch, sheet, "$15:$15", [row]));
        Assert.False(invalid.IsValid);
        Assert.Equal((16_384, 16_383, 1), (invalid.FormulaCount, invalid.ValidCount, invalid.ErrorCount));
        var error = Assert.Single(invalid.Errors!);
        Assert.Equal("invalid-reference", error.Category);
        Assert.Equal(("XFD15", 15, 16_384), (error.CellAddress, error.Row, error.Column));
        Assert.Null(RequireSuccess(_commands.GetValues(batch, sheet, "A15")).Values[0][0]);
        Assert.Equal("guard", RequireSuccess(_commands.GetValues(batch, sheet, "XFD15")).Values[0][0]);
    }

    [Fact]
    public void ValidateFormulas_NamedTargetResolvesSheetAndAcceptsExcelRangeEndpointsAndErrorLiteral()
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        string name = "Validation_" + Guid.NewGuid().ToString("N");
        _fixture.Send("namedrange.create", new { name, reference = $"'{sheet}'!$F$10:$H$10" });
        _fixture.RegisterNamedRangeForCleanup(name);
        RequireSuccess(_commands.SetValues(batch, sheet, "B6:B8", [[1], [2], [4]]));
        RequireSuccess(_commands.SetValues(batch, sheet, "F10:H10", [["first", "second", "third"]]));
        List<List<object?>> formulas =
        [
            ["=IFERROR(#DIV/0!,42)", $"=SUM({sheet}!B6:{sheet}!B8)", $"=SUM(B6:{sheet}!B8)"]
        ];

        var result = RequireSuccess(_commands.ValidateFormulas(batch, string.Empty, name, formulas));
        Assert.Equal(sheet, result.SheetName);
        Assert.True(result.IsValid);
        Assert.Equal((3, 3, 0), (result.FormulaCount, result.ValidCount, result.ErrorCount));
        Assert.Null(result.Errors);
        Assert.Equal(["first", "second", "third"], RequireSuccess(_commands.GetValues(batch, sheet, "F10:H10")).Values[0]);

        RequireSuccess(_commands.SetFormulas(batch, sheet, "F11:H11", formulas));
        var values = Assert.Single(RequireSuccess(_commands.GetValues(batch, sheet, "F11:H11")).Values);
        RangeReadAssertions.Number(42, values[0]);
        RangeReadAssertions.Number(7, values[1]);
        RangeReadAssertions.Number(7, values[2]);
    }
}
