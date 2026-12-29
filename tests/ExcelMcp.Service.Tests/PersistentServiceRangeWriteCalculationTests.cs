using Sbroenne.ExcelMcp.Core.Commands.Calculation;
using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

[Collection("ServiceWorkflow")]
[Trait("Category", "Integration")]
[Trait("Layer", "Service")]
[Trait("Feature", "Range")]
[Trait("RequiresExcel", "true")]
public sealed class PersistentServiceRangeWriteCalculationTests(
    PersistentServiceWorkbookFixture fixture) :
    PersistentServiceWorkbookTestBase(fixture),
    IClassFixture<PersistentServiceWorkbookFixture>
{
    [Theory]
    [InlineData(CalculationMode.Automatic)]
    [InlineData(CalculationMode.Manual)]
    [InlineData(CalculationMode.SemiAutomatic)]
    public async Task Writes_RestoreCalculationAfterProtectedFailureAndSuccess(CalculationMode mode)
    {
        var batch = _fixture.BatchToken;
        var calculation = _fixture.CreateCommands<ICalculationModeCommands>();
        var sheetName = _fixture.CreateTestSheet(batch);
        var name = $"WriteMode_{Guid.NewGuid():N}";
        _fixture.Send("namedrange.create", new { name, reference = $"'{sheetName}'!$C$1" });
        _fixture.RegisterNamedRangeForCleanup(name);
        (string Command, object Args)[] writes =
        [
            ("range.set-values", new { sheetName, rangeAddress = "A1", values = new List<List<string>> { new() { "first" } } }),
            ("range.set-formulas", new { sheetName, rangeAddress = "B1", formulas = new List<List<string>> { new() { "=1+2" } } }),
            ("namedrange.write", new { name, value = "last" })
        ];

        void Protect(bool isProtected) => _fixture.Send("worksheetstyle.set-protection", new { sheetName, isProtected });
        void AssertMode() => Assert.Equal((int)mode, RequireSuccess(calculation.GetSettings(batch)).ModeValue);

        var previous = (CalculationMode)RequireSuccess(calculation.GetSettings(batch)).ModeValue;
        bool protectedSheet = false;
        var failure = await Record.ExceptionAsync(async () =>
        {
            RequireSuccess(calculation.SetSettings(batch, mode));
            Protect(true);
            protectedSheet = true;
            foreach (var (command, args) in writes)
            {
                await _fixture.SendForFailureAsync(command, args);
                AssertMode();
            }
            var empty = RequireSuccess(_commands.GetValues(batch, sheetName, "A1:C1"));
            var blankRow = Assert.Single(empty.Values);
            Assert.Equal(3, blankRow.Count);
            Assert.All(blankRow, Assert.Null);

            Protect(false);
            protectedSheet = false;
            foreach (var (command, args) in writes)
            {
                _fixture.Send(command, args);
                AssertMode();
            }
            var cells = RequireSuccess(_commands.GetFormulas(batch, sheetName, "A1:C1"));
            Assert.Equal(["", "=1+2", ""], Assert.Single(cells.Formulas));
            var values = Assert.Single(cells.Values);
            Assert.Equal("first", values[0]);
            Assert.Equal("last", values[2]);
        });
        PersistentServiceCleanupFailures.Run(
            () => PersistentServiceCleanupFailures.ThrowIfFailed(failure),
            () => { if (protectedSheet) Protect(false); },
            () => RequireSuccess(calculation.SetSettings(batch, previous)));
    }
}
