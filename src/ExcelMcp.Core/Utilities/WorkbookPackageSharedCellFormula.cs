using System.Security.Cryptography;
using System.Text;
using Sbroenne.ExcelMcp.Core.Commands.Range;

namespace Sbroenne.ExcelMcp.Core.Utilities;

public static partial class WorkbookPackageComparison
{
    // Keep a single key per group. A sparse ref can cover the entire grid, and the
    // master can appear after its followers. Only actual shared members participate.
    private sealed class SharedCellFormula
    {
        private PrintRectangle _extent;
        private int _left = int.MaxValue, _top = int.MaxValue, _right, _bottom;
        internal string? Key { get; private set; }
        internal bool Valid => Key is not null && _extent.Contains(_left, _top) && _extent.Contains(_right, _bottom);

        internal bool Add(int column, int row, string? range, string text)
        {
            _left = Math.Min(_left, column);
            _top = Math.Min(_top, row);
            _right = Math.Max(_right, column);
            _bottom = Math.Max(_bottom, row);
            // As in audit-print, only a ref declares a master. Excel ignores follower text.
            if (range is null)
                return true;
            if (Key is not null || string.IsNullOrWhiteSpace(text) || !TryRectangle(range, out _extent))
                return false;
            Key = RelativeFormulaKey(text, column, row);
            return true;
        }
    }

    private static bool SameFormula(SavedCell? a, SavedCell? b, string address)
    {
        if (a?.Group is null && b?.Group is null)
            return a?.Formula == b?.Formula;
        if (a?.Formula is null || b?.Formula is null)
            return false;
        if (a.Group is not null && b.Group is not null)
            return a.Group.Key == b.Group.Key;
        if (!RangeHelpers.TryParseCellReference(address, out int column, out int row))
            throw new InvalidDataException("A previously validated cell address could not be parsed.");
        return (a.Group?.Key ?? RelativeFormulaKey(a.Formula, column, row)) ==
            (b.Group?.Key ?? RelativeFormulaKey(b.Formula, column, row));
    }

    // Compare relative offsets, not si or the spelling of a translated A1 reference.
    // For ambiguous tokens, require identical source and origin instead of guessing.
    // NUL delimiters cannot occur in XML. Hash once to bound repeated comparisons.
    private static string RelativeFormulaKey(string text, int column, int row)
    {
        static string Hash(string value) => Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(value)));
        string Opaque() => FormattableString.Invariant($"{column},{row}:{Hash(text)}");
        if (text.Length > 32768)
            return Opaque();
        var key = new StringBuilder(text.Length);
        bool afterReference = false;
        for (int i = 0; i < text.Length;)
        {
            int start = i;
            char c = text[i++];
            if (c is '"' or '\'')
            {
                // A reference-looking sheet name such as Q1 in Q1:'Sheet 2'!A1
                // must not move relative to the shared formula's master.
                if (c == '\'' && IsSheetSpan(text, start))
                    return Opaque();
                // Doubled delimiters form adjacent quoted spans and remain verbatim.
                int end = text.IndexOf(c, i);
                if (end < 0)
                    return Opaque();
                i = end + 1;
            }
            else if (IsNameCharacter(c))
            {
                while (i < text.Length && IsNameCharacter(text[i]))
                    i++;
                if (i < text.Length && text[i] == '!' && IsSheetSpan(text, start))
                    return Opaque();
                if (i - start <= 12 && (i == text.Length || text[i] is not ('!' or '(')))
                {
                    string token = text[start..i];
                    if (RangeHelpers.TryParseCellReference(token, out int x, out int y))
                    {
                        if (token.Any(ch => !char.IsAsciiLetterUpper(ch) && !char.IsAsciiDigit(ch) && ch != '$') ||
                            token.AsSpan().TrimStart("$ABCDEFGHIJKLMNOPQRSTUVWXYZ").StartsWith("0", StringComparison.Ordinal))
                            return Opaque();
                        bool fixedColumn = token[0] == '$', fixedRow = token.AsSpan(1).Contains('$');
                        key.Append(FormattableString.Invariant(
                            $"\0{(fixedColumn ? 'A' : 'R')}{(fixedColumn ? x : x - column)},{(fixedRow ? 'A' : 'R')}{(fixedRow ? y : y - row)}\0"));
                        afterReference = true;
                        continue;
                    }
                }
            }
            else if (c is '[' or ']' || (c == ':' && !afterReference))
            {
                // Structured/external references, 3-D references and whole axes.
                return Opaque();
            }
            key.Append(text, start, i - start);
            afterReference = false;
        }
        return Hash(key.ToString());

        static bool IsNameCharacter(char ch) => char.IsLetterOrDigit(ch) || ch is '$' or '_' or '.' or '\\';
    }
}
