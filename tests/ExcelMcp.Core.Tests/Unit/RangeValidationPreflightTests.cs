using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Commands.Range;
using Sbroenne.ExcelMcp.Core.Commands.Table;
using Sbroenne.ExcelMcp.Core.Tests.Helpers;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("RequiresExcel", "false")]
[Trait("Feature", "Range")]
public sealed class RangeValidationPreflightTests
{
    [Theory]
    [InlineData("list", null, "ignored")]
    [InlineData("custom", "", "ignored")]
    [InlineData("whole", null, "")]
    [InlineData("decimal", null, null)]
    [InlineData("date", null, null)]
    [InlineData("time", null, null)]
    [InlineData("textLength", null, null)]
    public void ValidateRange_MissingRequiredFormula_RejectsBeforeExecutingExcel(
        string type, string? formula1, string? formula2)
    {
        using var batch = ExcelInterfaceProxy.Create<IExcelBatch>((method, _) =>
            method.Name == nameof(IDisposable.Dispose)
                ? null
                : throw new InvalidOperationException($"Excel batch was accessed through {method.Name}."));

        var failure = Assert.Throws<ArgumentException>(() => ValidateRange(batch, type, formula1, formula2));

        Assert.Equal("formula1", failure.ParamName);
    }

    [Theory]
    [InlineData("any", null, null)]
    [InlineData("whole", null, "10")]
    [InlineData("list", "=CategoryList", null)]
    public void ValidateRange_AcceptedArgumentShape_ReachesExcel(
        string type, string? formula1, string? formula2)
    {
        var expected = new InvalidOperationException("Reached Excel execution.");
        using var batch = ExcelInterfaceProxy.Create<IExcelBatch>((method, _) =>
            method.Name == nameof(IDisposable.Dispose) ? null : throw expected);

        var failure = Assert.Throws<InvalidOperationException>(() => ValidateRange(batch, type, formula1, formula2));

        Assert.Same(expected, failure);
    }

    [Theory]
    [InlineData("1e-400")]
    [InlineData("1e-308")]
    [InlineData("9007199254740993")]
    [InlineData("[1,2]")]
    [InlineData("{\"id\":1}")]
    public void UnsafeCellInLastColumn_RejectsBeforeAnyExcelAccess(string token)
    {
        using var batch = ExcelInterfaceProxy.Create<IExcelBatch>((method, _) =>
            method.Name == nameof(IDisposable.Dispose)
                ? null
                : throw new InvalidOperationException($"Unexpected Excel access through {method.Name}."));
        var ranges = new RangeCommands();
        List<List<object?>> cells = [["first", System.Text.Json.JsonElement.Parse(token)]];
        Assert.Throws<ArgumentException>(() => ranges.SetValues(batch, "Data", "A1:B1", cells));
        Assert.Throws<ArgumentException>(() => ranges.SetFormulas(batch, "Data", "A1:B1", cells));
        Assert.Throws<ArgumentException>(() => ranges.ValidateFormulas(batch, "Data", "A1:B1", cells));
        Assert.Throws<ArgumentException>(() => new TableCommands().Append(batch, "Input", cells));
    }

    [Fact]
    public void FormulaPreflight_ReportsPositionBeforeWritingOrValidating()
    {
        using var batch = ExcelInterfaceProxy.Create<IExcelBatch>((method, _) =>
            method.Name == nameof(IDisposable.Dispose)
                ? null
                : throw new InvalidOperationException($"Unexpected Excel access through {method.Name}."));
        var ranges = new RangeCommands();
        foreach (object value in new object[] { System.Text.Json.JsonElement.Parse("1e-400"), 9007199254740993L, 0.10000000000000001m })
        {
            List<List<object?>> cells = [["=1", value]];
            var write = Assert.Throws<ArgumentException>(() => ranges.SetFormulas(batch, "Data", "A1:B1", cells));
            var check = Assert.Throws<ArgumentException>(() => ranges.ValidateFormulas(batch, "Data", "A1:B1", cells));
            Assert.Contains("formulas[0][1]", write.Message, StringComparison.Ordinal);
            Assert.Contains("formulas[0][1]", check.Message, StringComparison.Ordinal);
        }
    }

    [Theory]
    [InlineData("values")]
    [InlineData("formulas")]
    [InlineData("validate-null")]
    [InlineData("validate-length")]
    [InlineData("validate-constant")]
    [InlineData("literal")]
    [InlineData("append")]
    [InlineData("replace")]
    [InlineData("find")]
    [InlineData("long-pattern")]
    public void InvalidCellInput_DoesNotAccessTheExcelBatch(string scenario)
    {
        using var batch = ExcelInterfaceProxy.Create<IExcelBatch>((method, _) =>
            method.Name == nameof(IDisposable.Dispose)
                ? null
                : throw new InvalidOperationException($"Unexpected Excel access through {method.Name}."));
        var ranges = new RangeCommands();
        const string embeddedNull = "=1+2\0+8";
        List<List<object?>> cells = [["first", embeddedNull]];
        Assert.Throws<ArgumentException>(() =>
        {
            switch (scenario)
            {
                case "values": ranges.SetValues(batch, "Data", "A1", [[new string('x', 32768)]]); break;
                case "formulas": ranges.SetFormulas(batch, "Data", "A1:B1", cells); break;
                case "validate-null": ranges.ValidateFormulas(batch, "Data", "A1:B1", cells); break;
                case "validate-length": ranges.ValidateFormulas(batch, "Data", "A1", [["=" + new string('1', 8192)]]); break;
                case "validate-constant": ranges.ValidateFormulas(batch, "Data", "A1", [[new string('x', 32768)]]); break;
                case "literal": ranges.SetValues(batch, "Data", "A1:B1", cells, literalText: true); break;
                case "append": new TableCommands().Append(batch, "Input", cells); break;
                case "replace": ranges.Replace(batch, "Data", "A1:B1", "c?t", "x", new ReplaceOptions { ReplaceAll = false }); break;
                case "long-pattern": ranges.Find(batch, "Data", "A1", new string('x', 256)); break;
                case "find": ranges.Find(batch, "Data", "A1", embeddedNull); break;
                default: throw new InvalidOperationException();
            }
        });
    }

    private static void ValidateRange(IExcelBatch batch, string type, string? formula1, string? formula2) =>
        new RangeCommands().ValidateRange(batch, "Inputs", "A1", type, null, formula1, formula2,
            null, null, null, null, null, null, null, null, null);
}
