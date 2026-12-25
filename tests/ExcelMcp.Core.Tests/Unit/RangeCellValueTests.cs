using System.Text.Json;
using Sbroenne.ExcelMcp.Core.Commands.Range;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("Feature", "Range")]
[Trait("RequiresExcel", "false")]
public sealed class RangeCellValueTests
{
    [Theory]
    [InlineData("1e400")]
    [InlineData("-1e400")]
    public void ConvertToCellValue_RejectsJsonOverflow(string json)
    {
        using var document = JsonDocument.Parse(json);

        Assert.Throws<ArgumentException>(() => RangeHelpers.ConvertToCellValue(document.RootElement));
    }

    [Theory]
    [InlineData("1e-400")]
    [InlineData("-0.001E-398")]
    [InlineData("1e-320")]
    [InlineData("-1e-308")]
    [InlineData("9007199254740993")]
    [InlineData("9007199254740993.0")]
    [InlineData("100000000000000000001")]
    [InlineData("12345678901234567e-1")]
    [InlineData("0.10000000000000001")]
    [InlineData("1.00000000000000001")]
    public void ConvertToCellValue_RejectsNumbersThatAliasDifferentInputs(string token)
    {
        Assert.Throws<ArgumentException>(() => RangeHelpers.ConvertToCellValue(JsonElement.Parse(token)));
        Assert.Equal("'" + token, RangeHelpers.ConvertToCellValue(token, literalText: true));
    }

    [Theory]
    [InlineData("-0.00e-400", 0d)]
    [InlineData("0e999", 0d)]
    [InlineData("1e-305", 1e-305)]
    [InlineData("1.0000000000000002", 1.0000000000000002)]
    [InlineData("-0.0010000000000000000e+2", -0.1)]
    [InlineData("1234567890123456", 1234567890123456d)]
    [InlineData("9007199254740992.0", 9007199254740992d)]
    [InlineData("100000000000000000000", 1e20)]
    [InlineData("0.30000000000000004", 0.30000000000000004)]
    public void ConvertToCellValue_PreservesEquivalentNumericSpellings(string token, double expected) =>
        Assert.Equal(expected, Assert.IsType<double>(RangeHelpers.ConvertToCellValue(JsonElement.Parse(token))));

    [Theory]
    [InlineData(double.NaN)]
    [InlineData(double.PositiveInfinity)]
    [InlineData(double.NegativeInfinity)]
    [InlineData(float.NaN)]
    [InlineData(float.PositiveInfinity)]
    [InlineData(float.NegativeInfinity)]
    public void ConvertToCellValue_RejectsNonFiniteNumbers(object value) =>
        Assert.Throws<ArgumentException>(() => RangeHelpers.ConvertToCellValue(value));

    [Fact]
    public void ConvertToCellValue_PreservesFiniteValuesAndLiteralNumberText()
    {
        using var whole = JsonDocument.Parse("42");
        using var fraction = JsonDocument.Parse("125e-2");

        Assert.Equal(42d, Assert.IsType<double>(RangeHelpers.ConvertToCellValue(whole.RootElement)));
        Assert.Equal(1.25, Assert.IsType<double>(RangeHelpers.ConvertToCellValue(fraction.RootElement)));
        Assert.Equal(1.25f, Assert.IsType<float>(RangeHelpers.ConvertToCellValue(1.25f)));
        Assert.Equal("'1e400", RangeHelpers.ConvertToCellValue("1e400", literalText: true));
    }
}
