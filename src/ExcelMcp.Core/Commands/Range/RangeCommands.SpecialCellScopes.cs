using System.Drawing;
using System.Globalization;
using Sbroenne.ExcelMcp.ComInterop;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands.Range;

public partial class RangeCommands
{
    private static Rectangle CellBounds(Excel.Range area)
    {
        var (rows, columns) = RangeHelpers.GetDimensions(area);
        return new Rectangle(area.Column, area.Row, columns, rows);
    }

    private static long CellCount(Rectangle cells) => (long)cells.Width * cells.Height;

    private static IEnumerable<(int Index, List<Rectangle>? Uncovered)> SpecialCellScopes(Excel.Areas areas, CancellationToken ct)
    {
        int count = areas.Count;
        if (count == 1)
        {
            yield return (1, null);
            yield break;
        }

        var bounds = new Rectangle[count];
        for (int i = 0; i < count; i++)
        {
            ct.ThrowIfCancellationRequested();
            Excel.Range? area = null;
            try
            {
                area = areas[i + 1];
                bounds[i] = CellBounds(area);
            }
            finally
            {
                ComUtilities.Release(ref area);
            }
        }

        foreach (var (index, uncovered) in UniqueScopes(bounds, ct))
            yield return (index + 1, uncovered);
    }

    // Union and RefersToRange can return the same rectangles in different orders.
    // Visit them in sheet order so the same overlaps give the same output addresses.
    internal static IEnumerable<(int Index, List<Rectangle>? Uncovered)> UniqueScopes(Rectangle[] bounds, CancellationToken ct)
    {
        var active = new List<Rectangle>();
        foreach (int i in Enumerable.Range(0, bounds.Length)
            .OrderBy(i => bounds[i].Top).ThenBy(i => bounds[i].Left)
            .ThenByDescending(i => bounds[i].Bottom).ThenByDescending(i => bounds[i].Right))
        {
            ct.ThrowIfCancellationRequested();
            var scope = bounds[i];
            active.RemoveAll(prior => prior.Bottom <= scope.Top);
            var uncovered = UncoveredCells(scope, active, ct);
            if (uncovered is { Count: 0 })
                continue;
            active.Add(scope);
            yield return (i, uncovered);
        }
    }

    // Null keeps the original area intact. An empty list means no new cells.
    private static List<Rectangle>? UncoveredCells(Rectangle scope, List<Rectangle> visited, CancellationToken ct)
    {
        List<Rectangle>? pieces = null;
        foreach (var prior in visited)
        {
            ct.ThrowIfCancellationRequested();
            if (!scope.IntersectsWith(prior))
                continue;

            pieces ??= [scope];
            for (int index = pieces.Count - 1; index >= 0; index--)
            {
                var piece = pieces[index];
                if (!piece.IntersectsWith(prior))
                    continue;

                var cut = Rectangle.Intersect(piece, prior);
                pieces.RemoveAt(index);
                // Earlier scopes start at or above this piece. Right and Bottom are exclusive.
                if (cut.Bottom < piece.Bottom)
                    pieces.Add(Rectangle.FromLTRB(piece.Left, cut.Bottom, piece.Right, piece.Bottom));
                if (piece.Left < cut.Left)
                    pieces.Add(Rectangle.FromLTRB(piece.Left, cut.Top, cut.Left, cut.Bottom));
                if (cut.Right < piece.Right)
                    pieces.Add(Rectangle.FromLTRB(cut.Right, cut.Top, piece.Right, cut.Bottom));
            }
            if (pieces.Count == 0)
                break;
        }
        return pieces;
    }

    // Always query Excel on the original area. A fully hidden fragment created
    // by splitting the input could exhaust the bounded no-match verification.
    private static void AddSpecialCellArea(Excel.Range area, List<SpecialCellArea> matches,
        List<Rectangle>? uncovered, CancellationToken ct)
    {
        if (uncovered is null)
        {
            matches.Add(new SpecialCellArea(area.Address, area.Row, area.Column,
                Convert.ToInt64((object)area.CountLarge, CultureInfo.InvariantCulture)));
            return;
        }

        var bounds = CellBounds(area);
        foreach (var part in uncovered)
        {
            ct.ThrowIfCancellationRequested();
            if (!bounds.IntersectsWith(part))
                continue;

            var cells = Rectangle.Intersect(bounds, part);
            string address = cells == bounds ? area.Address : AbsoluteCellAddress(cells);
            matches.Add(new SpecialCellArea(address, cells.Top, cells.Left, CellCount(cells)));
        }
    }

    private static string AbsoluteCellAddress(Rectangle cells)
    {
        string first = FormattableString.Invariant($"${GetColumnLetter(cells.Left)}${cells.Top}");
        return CellCount(cells) == 1 ? first : FormattableString.Invariant($"{first}:${GetColumnLetter(cells.Right - 1)}${cells.Bottom - 1}");
    }
}
