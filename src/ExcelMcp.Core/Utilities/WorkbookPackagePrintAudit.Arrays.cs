using Sbroenne.ExcelMcp.Core.Models;

namespace Sbroenne.ExcelMcp.Core.Utilities;

public static partial class WorkbookPackageComparison
{
    // Merge the next member of each array with the ordered worksheet stream.
    // An absent row or cell still represents a missing result inside the array.
    private sealed record PrintArray(PrintRectangle Area, bool? Direct, bool Broken);

    private sealed class PrintArrays(PrintRectangle[] areas, WorkbookPrintSheetAudit report)
    {
        private readonly PriorityQueue<PrintArray, (int Row, int Column)> _members = new();
        private int _remaining = 500_000;
        private int[]? _lastArrayRow;
        private int _remainingColumns = 1_000_000;

        internal void Add(int row, int column, string? range, bool valid, bool? direct, bool broken, ref int budget)
        {
            if (!valid || range is null || !TryRectangle(range, out var area) ||
                area.Top != row || area.Left != column)
            {
                report.MarkIncomplete("arrayFormula", scanIncomplete: true);
                return;
            }
            // Anchors arrive in row order. Even an out-of-scope array can
            // overlap the anchor of one whose results are being printed.
            int width = area.Right - column + 1;
            if (width > _remainingColumns)
            {
                report.MarkIncomplete("arrayFormulaLimit", scanIncomplete: true);
                return;
            }
            _remainingColumns -= width;
            _lastArrayRow ??= new int[16_385];
            var occupied = _lastArrayRow.AsSpan(column, width);
            foreach (int previousEnd in occupied)
            {
                if (previousEnd >= row)
                {
                    report.MarkIncomplete("arrayFormula", scanIncomplete: true);
                    return;
                }
            }
            occupied.Fill(area.Bottom);
            if (!areas.Any(area.Intersects))
                return;
            long size = (long)width * (area.Bottom - row + 1);
            if (size > _remaining || size > budget)
            {
                report.MarkIncomplete("arrayFormulaLimit", scanIncomplete: true);
                return;
            }
            _remaining -= (int)size;
            budget -= (int)size;
            Advance(new PrintArray(area, direct, broken), row, column);
        }

        private void Advance(PrintArray array, int row, int column)
        {
            if (column < array.Area.Right)
                _members.Enqueue(array, (row, column + 1));
            else if (row < array.Area.Bottom)
                _members.Enqueue(array, (row + 1, array.Area.Left));
        }

        internal PrintArray? Take(int row, int column, Action<int, int, PrintArray> missing, CancellationToken token)
        {
            PrintArray? match = null;
            while (_members.TryPeek(out var array, out var next) && next.CompareTo((row, column)) <= 0)
            {
                token.ThrowIfCancellationRequested();
                _members.Dequeue();
                if (next == (row, column))
                    match = array;
                else if (areas.Any(area => area.Contains(next.Column, next.Row)))
                    missing(next.Row, next.Column, array);
                Advance(array, next.Row, next.Column);
            }
            return match;
        }
    }
}
