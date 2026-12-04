using Sbroenne.ExcelMcp.Core.Commands.Chart;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Category", "Unit")]
[Trait("Layer", "Core")]
[Trait("Feature", "ChartDepth")]
[Trait("RequiresExcel", "false")]
[Trait("Speed", "Fast")]
public sealed class ChartTypeMappingTests
{
    // Excel's chart creation and type setters consume these native XlChartType values.
    [Theory]
    [InlineData(ChartType.Sunburst, 120)]
    [InlineData(ChartType.ColumnLineCombo, 113)]
    public void ChartType_UsesDocumentedNativeValue(ChartType chartType, int nativeValue)
    {
        Assert.Equal(nativeValue, (int)chartType);
    }
}
