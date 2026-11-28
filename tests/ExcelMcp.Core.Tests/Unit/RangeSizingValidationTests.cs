using Sbroenne.ExcelMcp.Core.Commands.Range;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("Feature", "Range")]
[Trait("Speed", "Fast")]
[Trait("RequiresExcel", "false")]
public sealed class RangeSizingValidationTests
{
    [Theory]
    [InlineData(0.249)]
    [InlineData(255.01)]
    [InlineData(409)]
    [InlineData(double.NaN)]
    [InlineData(double.PositiveInfinity)]
    public void SetColumnWidth_RejectsValuesOutsideNativeCharacterWidthBounds(double width)
    {
        var exception = Assert.ThrowsAny<ArgumentException>(() =>
            new RangeCommands().SetColumnWidth(null!, "Sheet1", "A:A", width));

        Assert.Equal("columnWidth", exception.ParamName);
        Assert.Contains("Excel character-width units", exception.Message, StringComparison.Ordinal);
        Assert.Contains("255", exception.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(-0.01)]
    [InlineData(409.01)]
    [InlineData(double.NaN)]
    [InlineData(double.NegativeInfinity)]
    public void SetRowHeight_RejectsValuesOutsideNativePointBounds(double height)
    {
        var exception = Assert.ThrowsAny<ArgumentException>(() =>
            new RangeCommands().SetRowHeight(null!, "Sheet1", "1:1", height));

        Assert.Equal("rowHeight", exception.ParamName);
        Assert.Contains("409 points", exception.Message, StringComparison.Ordinal);
    }
}
