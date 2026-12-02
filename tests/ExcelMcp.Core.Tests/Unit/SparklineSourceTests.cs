using Sbroenne.ExcelMcp.Core.Commands.Drawing;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Category", "Unit")]
[Trait("Layer", "Core")]
[Trait("Feature", "Drawing")]
[Trait("RequiresExcel", "false")]
public sealed class SparklineSourceTests
{
    [Theory]
    [InlineData("=$B$2:$E$2", "$ summary", "B2:E2")]
    [InlineData("='$ Summary'!$B$2:$E$2", "$ summary", "B2:E2")]
    [InlineData("'O''Brien !$'!$B$2:$E$2", "O'Brien !$", "B2:E2")]
    [InlineData("'O''Brien !$'!$B$2:$E$2", "Output", "'O''Brien !$'!B2:E2")]
    [InlineData("'[Source$.xlsx]Output'!$B$2:$E$2", "Output", "'[Source$.xlsx]Output'!B2:E2")]
    public void ReadbackKeepsOnlyTheNecessaryQualifier(string source, string destinationSheet, string expected)
    {
        Assert.Equal(expected, DrawingCommands.FormatSparklineSource(source, destinationSheet));
    }
}
