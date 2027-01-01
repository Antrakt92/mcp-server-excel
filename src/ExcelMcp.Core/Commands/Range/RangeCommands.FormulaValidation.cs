using System.Text.RegularExpressions;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Excel = Microsoft.Office.Interop.Excel;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;

namespace Sbroenne.ExcelMcp.Core.Commands.Range;

/// <summary>
/// Range formula validation operations
/// Read-only lexical checks and local worksheet-name validation; not an Excel formula compiler.
/// </summary>
public partial class RangeCommands
{
    private const string SheetToken = @"(?:'(?:[^']|'')+'|(?:\[[^\]]+\])?[\p{L}\p{Nd}_.$\\]+)";
    private static readonly Regex FormulaQualifier = new(
        $@"(?:(?<first>{SheetToken}):)?(?<last>{SheetToken})$",
        RegexOptions.CultureInvariant | RegexOptions.RightToLeft);

    /// <inheritdoc />
    public RangeFormulaValidationResult ValidateFormulas(IExcelBatch batch, string sheetName, string rangeAddress, List<List<object?>>? formulas = null, string? formulasFile = null)
    {
        // Resolve formula cells (formulas, text, numbers, booleans, null) from inline parameter or file
        var resolvedFormulas = ParameterTransforms.ResolveFormulaCellsOrFile(formulas, formulasFile);
        foreach (var row in resolvedFormulas)
        {
            foreach (string cell in row)
                RangeHelpers.ValidateCellInput(cell);
        }

        var result = new RangeFormulaValidationResult
        {
            FilePath = batch.WorkbookPath,
            RangeAddress = rangeAddress,
            Formulas = resolvedFormulas,
            FormulaCount = resolvedFormulas.Sum(row => row.Count),
            IsValid = true
        };

        return batch.Execute((ctx, ct) =>
        {
            var errors = new List<FormulaValidationError>();
            var sheetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            Excel.Sheets? sheets = null;
            try
            {
                sheets = ctx.Book.Worksheets;
                for (int index = 1; index <= sheets.Count; index++)
                {
                    ct.ThrowIfCancellationRequested();
                    Excel.Worksheet? sheet = null;
                    try
                    {
                        sheet = (Excel.Worksheet)sheets[index];
                        sheetNames.Add(sheet.Name);
                    }
                    finally { ComUtilities.Release(ref sheet); }
                }
            }
            finally { ComUtilities.Release(ref sheets); }
            int validCount = 0;

            Excel.Range? target = null;
            int startRow;
            int startCol;
            try
            {
                target = RangeHelpers.ResolveRange(ctx.Book, sheetName, rangeAddress, out string? targetError)
                    ?? throw new ArgumentException(targetError ?? RangeHelpers.GetResolveError(sheetName, rangeAddress), nameof(rangeAddress));
                // Same rectangle/payload geometry as set-formulas, without inspecting or changing content.
                ValidateContentWriteDimensions(target, resolvedFormulas, nameof(formulas), "Formula");
                // Whole rows and columns have no A1 cell in their displayed address.
                startRow = target.Row;
                startCol = target.Column;
                result.SheetName = GetResolvedSheetName(target);
            }
            finally { ComUtilities.Release(ref target); }

            int currentRow = startRow;
            foreach (var formulaRow in resolvedFormulas)
            {
                int currentCol = startCol;
                foreach (var formula in formulaRow)
                {
                    ct.ThrowIfCancellationRequested();
                    // Empty cells and constants (text, numbers, booleans) are valid; only '=' formulas need checks
                    if (string.IsNullOrWhiteSpace(formula) || !formula.StartsWith('='))
                    {
                        validCount++;
                        currentCol++;
                        continue;
                    }

                    string cellAddress = $"{RangeHelpers.ColumnLetters(currentCol)}{currentRow}";
                    var validationErrors = ValidateSingleFormula(formula, cellAddress, currentRow, currentCol, sheetNames);
                    if (validationErrors.Count == 0)
                    {
                        validCount++;
                    }
                    else
                    {
                        result.IsValid = false;
                        errors.AddRange(validationErrors);
                    }

                    currentCol++;
                }
                currentRow++;
            }

            result.ValidCount = validCount;
            result.ErrorCount = errors.Count;
            if (errors.Count > 0)
            {
                result.Errors = errors;
            }

            result.Success = true;
            return result;
        });
    }

    /// <summary>
    /// Validates a single formula and returns list of validation errors
    /// </summary>
    internal static List<FormulaValidationError> ValidateSingleFormula(string formula, string cellAddress, int row, int col, IReadOnlySet<string>? sheetNames = null)
    {
        var errors = new List<FormulaValidationError>();
        void Error(string message, string category = "syntax-error") => errors.Add(new FormulaValidationError
        {
            CellAddress = cellAddress,
            Row = row,
            Column = col,
            Formula = formula,
            Message = message,
            Category = category
        });
        int parentheses = 0;
        var bangs = new List<int>();
        for (int index = 1; index < formula.Length; index++)
        {
            char character = formula[index];
            if (character is '"' or '\'')
            {
                char quote = character;
                bool closed = false;
                while (++index < formula.Length)
                {
                    if (formula[index] != quote) continue;
                    if (index + 1 < formula.Length && formula[index + 1] == quote) { index++; continue; }
                    closed = true;
                    break;
                }
                if (!closed) Error("Unterminated quoted text or worksheet name.");
                continue;
            }
            if (character == '[')
            {
                // Structured-reference labels and external workbook labels are not formula syntax.
                int brackets = 1;
                while (++index < formula.Length && brackets != 0)
                {
                    if (formula[index] == '\'' && index + 1 < formula.Length) { index++; continue; }
                    if (formula[index] == '[') brackets++;
                    if (formula[index] == ']') brackets--;
                }
                index--;
                continue;
            }
            if (character == '(') parentheses++;
            if (character == ')')
            {
                if (parentheses == 0) Error("Extra closing parenthesis.");
                else parentheses--;
            }
            if (character == '!') bangs.Add(index);
        }
        if (parentheses > 0) Error($"Missing {parentheses} closing parenthesis(es).");
        if (sheetNames is null) return errors;
        foreach (int bang in bangs)
        {
            // The slash splits this error literal into tokens, leaving a misleading "0!" suffix.
            if (formula.AsSpan(0, bang).EndsWith("#DIV/0", StringComparison.OrdinalIgnoreCase)) continue;
            // Workbook-qualified UDF calls do not establish a local worksheet reference.
            if (Regex.IsMatch(formula[(bang + 1)..], @"^[\p{L}_][\p{L}\p{Nd}_.]*\s*\(", RegexOptions.CultureInvariant)) continue;
            var match = FormulaQualifier.Match(formula, 0, bang);
            if (!match.Success || match.Index > 0 && formula[match.Index - 1] == '#') continue;

            // In B6:Sheet!B8 the left token is a cell. In First:Last!B8 or 'B6:Last'!B8
            // both endpoints are sheet names. Keep the quotes until after this distinction.
            var first = match.Groups["first"];
            bool startsWithRange = first.Success && (match.Index > 0 && formula[match.Index - 1] == '!' ||
                RangeHelpers.TryParseCellReference(first.Value, out _, out _));
            string qualifier = startsWithRange ? match.Groups["last"].Value : match.Value;
            // External references cannot be resolved without opening files, and are left unverified.
            if (qualifier.Contains('[') || qualifier.Contains(']') ||
                qualifier.Contains('\\') || qualifier.Contains('/')) continue;
            foreach (string token in qualifier.Split(':'))
            {
                string name = token.Trim('\'').Replace("''", "'", StringComparison.Ordinal);
                if (sheetNames.Contains(name)) continue;
                // A book-like suffix is ambiguous on a standalone name, never on a local 3D endpoint.
                if (!qualifier.Contains(':') && Regex.IsMatch(name, @"\.(?:xlsx?|xlsm|xlsb|xlam|xla|xll)$",
                        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)) continue;
                Error($"Worksheet '{name}' does not exist in the selected workbook.", "invalid-reference");
            }
        }
        return errors;
    }

    /// <summary>
    /// Parses Excel cell address (e.g., "B1", "AA5") to (row, col) tuple
    /// </summary>
    internal static (int row, int col) ParseCellAddress(string cellAddress)
    {
        var match = Regex.Match(cellAddress, @"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})\z", RegexOptions.CultureInvariant);
        if (!match.Success) throw new ArgumentException("The validation target must start at an A1 cell reference.", nameof(cellAddress));
        int column = 0;
        foreach (char character in match.Groups[1].Value.ToUpperInvariant()) column = column * 26 + character - 'A' + 1;
        int row = int.Parse(match.Groups[2].Value, System.Globalization.CultureInfo.InvariantCulture);
        if (column > 16384 || row > 1048576) throw new ArgumentException("The validation target is outside Excel's worksheet bounds.", nameof(cellAddress));
        return (row, column);
    }
}
