using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;

namespace Sbroenne.ExcelMcp.Core.Utilities;

public static partial class WorkbookPackageComparison
{
    private sealed record ArrayCellFormula(PrintRectangle Extent, string Key);

    private sealed partial class CellBook
    {
        private int _remainingArrayMembers = MaxBookRecords;

        private ArrayCellFormula ReadArray(XElement formula, int column, int row)
        {
            if ((string?)formula.Attribute("ref") is not string range || !TryRectangle(range, out var extent) ||
                extent.Left != column || extent.Top != row || formula.HasElements || formula.Attribute("si") is not null ||
                string.IsNullOrWhiteSpace(formula.Value))
                throw _context.Invalid("arrayFormula");

            // NUL cannot occur in an XML formula. Share one bounded key across all
            // members, distinguishing the array from an ordinary formula at the anchor.
            string hash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(formula.Value)));
            return new ArrayCellFormula(extent, FormattableString.Invariant(
                $"\0array:{extent.Left},{extent.Top},{extent.Right},{extent.Bottom}:{hash}"));
        }

        private void ApplyArrays(CellSheet sheet, List<ArrayCellFormula> arrays)
        {
            // Validate the entire expansion before allocating any missing cache cells.
            int remaining = MaxResidentRecords;
            foreach (var array in arrays)
            {
                _token.ThrowIfCancellationRequested();
                var area = array.Extent;
                long size = (long)(area.Right - area.Left + 1) * (area.Bottom - area.Top + 1);
                if (size > remaining || size > _remainingArrayMembers)
                    throw _context.Invalid("arrayFormulaLimit");
                remaining -= (int)size;
                _remainingArrayMembers -= (int)size;
            }

            // Only the top-left cell carries an f element. Other values inside
            // the extent are cached results, even if stored before the anchor.
            foreach (var (area, key) in arrays)
            {
                for (int column = area.Left; column <= area.Right; column++)
                {
                    string letters = ArrayColumn(column);
                    for (int row = area.Top; row <= area.Bottom; row++)
                    {
                        _token.ThrowIfCancellationRequested();
                        string address = FormattableString.Invariant($"{letters}{row}");
                        var cell = sheet.Cells.GetValueOrDefault(address);
                        if ((column != area.Left || row != area.Top) && cell?.Formula is not null)
                            throw _context.Invalid("arrayFormula");
                        if (cell is null)
                            CountRecord();
                        sheet.Cells[address] = new SavedCell(key, cell?.Value, cell?.Style ?? sheet.DefaultStyle, null);
                    }
                }
            }
        }

        private static string ArrayColumn(int column)
        {
            Span<char> letters = stackalloc char[3];
            int i = letters.Length;
            while (column > 0)
            {
                column--;
                letters[--i] = (char)('A' + column % 26);
                column /= 26;
            }
            return new string(letters[i..]);
        }
    }
}
