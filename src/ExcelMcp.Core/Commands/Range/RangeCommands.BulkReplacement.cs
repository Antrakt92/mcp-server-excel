using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands.Range;

public partial class RangeCommands
{
    private static void ValidateBulkReplacement(ExcelContext context, Excel.Range range, string pattern,
        string replacement, ReplaceOptions options, CancellationToken ct)
    {
        if (replacement.Length > NativeSearchLimit)
            throw new ArgumentException("Excel multi-cell replacements support up to 255 UTF-16 code units.");
        if (options.MatchEntireCell || replacement.Length == 0)
            return;

        var (literal, minimumLength) = ParseReplacementPattern(pattern);
        if (replacement.Length <= minimumLength && !replacement.StartsWith('='))
            return;

        // Native Replace can change earlier matches, skip an overflowing cell and still report
        // success. Ask Excel only for candidates long enough to overflow even in the worst
        // case (one replacement per input character). Allow two UTF-16 units per wildcard.
        int threshold = Math.Min(NativeSearchLimit, RangeHelpers.FormulaTextLimit / (2 * replacement.Length) + 1);
        var comparison = options.MatchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        VisitMatches(range, singleCell: false, new string('?', threshold), new FindOptions(),
            Excel.XlFindLookIn.xlFormulas, ct, (cell, _) =>
            {
                bool hasFormula = cell.HasFormula is true;
                object? source = hasFormula ? ReadFormulas(context, cell) : cell.Value2;
                if (source is not string text)
                    return;
                int limit = hasFormula || replacement.StartsWith('=') || text.StartsWith('=')
                    ? RangeHelpers.FormulaTextLimit : RangeHelpers.CellTextLimit;
                long worstLength = text.Length + (long)(text.Length / minimumLength) * Math.Max(0, replacement.Length - minimumLength);
                if (worstLength <= limit)
                    return;
                if (literal is null)
                {
                    Excel.Range? match = null;
                    try
                    {
                        match = FindSingleCell(cell, pattern, Excel.XlFindLookIn.xlFormulas, false, options.MatchCase);
                        if (match is not null)
                            throw new ArgumentException(
                                "Cannot confirm the result length of this wildcard replacement. Narrow the range or use matchEntireCell.");
                    }
                    finally { ComUtilities.Release(ref match); }
                    return;
                }
                int index = text.IndexOf(literal, comparison);
                if (index >= 0)
                {
                    string updated = ReplaceLiteralMatches(text, literal, replacement, index, comparison, replaceAll: true);
                    RangeHelpers.ValidateCellInput(updated);
                }
            });
    }
}
