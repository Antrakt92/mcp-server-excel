using System.Drawing;
using Sbroenne.ExcelMcp.Core.Commands.Range;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("Feature", "Range")]
[Trait("RequiresExcel", "false")]
public sealed class SpecialCellScopeTests
{
    [Fact]
    public void DisjointScopes_MatchesCellByCellUnionAcrossOverlapsGapsAndRepeats()
    {
        Rectangle[] cases =
        [
            new(3, 1, 2, 8), new(1, 3, 8, 2), new(2, 2, 4, 4), new(4, 4, 3, 3),
            new(1, 1, 1, 1), new(3, 1, 1, 5), new(6, 6, 2, 2), new(7, 1, 2, 9)
        ];
        for (int mask = 1; mask < (1 << cases.Length); mask++)
        {
            var input = cases.Where((_, index) => (mask & (1 << index)) != 0).ToArray();
            var actual = DisjointScopes(input);
            Assert.Equal(actual, DisjointScopes([.. input.Reverse(), input[0]]));
            Assert.All(actual, area => Assert.True(area.Width > 0 && area.Height > 0));
            var cells = actual.SelectMany(Cells).ToList();
            Assert.Equal(cells.Count, cells.Distinct().Count());
            Assert.True(input.SelectMany(Cells).ToHashSet().SetEquals(cells), $"Different cell coverage for mask {mask}.");
        }

        static IEnumerable<(int Row, int Column)> Cells(Rectangle area)
        {
            for (int row = area.Top; row < area.Bottom; row++)
                for (int column = area.Left; column < area.Right; column++)
                    yield return (row, column);
        }
    }

    private static Rectangle[] DisjointScopes(Rectangle[] areas) =>
        RangeCommands.UniqueScopes(areas, CancellationToken.None)
            .SelectMany(scope => scope.Uncovered ?? [areas[scope.Index]])
            .ToArray();

    [Fact]
    public void FullSheet_CountsStayWideAndOneHiddenCellStillMeansMixed()
    {
        const long total = 16_384L * 1_048_576;
        var sheet = new Rectangle(1, 1, 16_384, 1_048_576);
        var corner = new Rectangle(16_384, 1_048_576, 1, 1);
        var uncovered = DisjointScopes([corner, sheet]);
        Assert.Equal(total, uncovered.Sum(cells => (long)cells.Width * cells.Height));
        Assert.Equal(sheet, Assert.Single(DisjointScopes([sheet, corner])));
        var summary = new CellVisibilitySummary(total, total - 1);
        Assert.Equal("mixed", summary.State);
        Assert.Equal(1, summary.HiddenCellCount);
        Assert.True(summary.VisiblePercent is > 99.99m and < 100m);
    }
}
