using System.Globalization;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;


namespace Sbroenne.ExcelMcp.Core.Commands.Range;

/// <summary>
/// Range formula operations (get/set formulas as 2D arrays)
/// </summary>
public partial class RangeCommands
{
    /// <inheritdoc />
    public RangeFormulaResult GetFormulas(IExcelBatch batch, string sheetName, string rangeAddress,
        FormulaReferenceStyle referenceStyle = FormulaReferenceStyle.A1)
    {
        ValidateFormulaReferenceStyle(referenceStyle);
        var result = new RangeFormulaResult
        {
            FilePath = batch.WorkbookPath,
            SheetName = sheetName,
            RangeAddress = rangeAddress
        };

        return batch.Execute((ctx, ct) =>
        {
            Excel.Range? range = null;
            try
            {
                range = RangeHelpers.ResolveRange(ctx.Book, sheetName, rangeAddress, out string? specificError);
                if (range == null)
                {
                    throw new InvalidOperationException(specificError ?? RangeHelpers.GetResolveError(sheetName, rangeAddress));
                }

                var values = new RangeValueResult
                {
                    FilePath = result.FilePath,
                    Values = result.Values,
                    CellErrors = result.CellErrors
                };
                ReadValueGrid(ctx, range, values, ct, result.Formulas, referenceStyle);
                result.SheetName = values.SheetName;
                result.RangeAddress = values.RangeAddress;
                result.RowCount = values.RowCount;
                result.ColumnCount = values.ColumnCount;

                result.Success = true;
                return result;
            }
            catch (System.Runtime.InteropServices.COMException comEx) when (comEx.HResult == unchecked((int)0x8007000E))
            {
                // E_OUTOFMEMORY - Excel's misleading error for sheet/range/session issues
                throw new InvalidOperationException($"Cannot read formulas from range '{rangeAddress}' on sheet '{sheetName}': {comEx.Message}", comEx);
            }
            finally
            {
                ComUtilities.Release(ref range);
            }
        });
    }

    /// <summary>
    /// A text constant such as "=abc" reports its text through Formula, exactly like a formula.
    /// Only when the formula text equals the displayed text is the cell ambiguous; then ask Excel.
    /// </summary>
    private static bool IsReturnedFormula(Excel.Range range, int row, int column, string formula, object? cellValue)
    {
        if (!formula.StartsWith('='))
            return false;
        if (cellValue is not string text || !string.Equals(text, formula, StringComparison.Ordinal))
            return true;

        Excel.Range? cells = null;
        Excel.Range? cell = null;
        try
        {
            cells = range.Cells;
            cell = (Excel.Range)cells[row, column];
            return Convert.ToBoolean((object)cell.HasFormula, CultureInfo.InvariantCulture);
        }
        finally
        {
            ComUtilities.Release(ref cell);
            ComUtilities.Release(ref cells);
        }
    }

    private static string ConvertMappedErrorForRead(
        object? cellValue,
        string formula,
        int row,
        int column,
        List<RangeCellError> cellErrors,
        int errorCode,
        ExcelErrorMapper.ExcelErrorInfo error)
    {
        cellErrors.Add(new RangeCellError
        {
            CellAddress = $"{GetColumnLetter(column)}{row}",
            ErrorName = error.Name,
            Formula = string.IsNullOrEmpty(formula) ? null : formula,
            Row = row,
            Column = column,
            CurrentValue = cellValue,
            ErrorCode = errorCode,
            ErrorMessage = $"{error.Name} - {error.Description}",
            Suggestion = error.Suggestion
        });

        return error.Name;
    }

    /// <summary>
    /// Converts 1-based column index to Excel column letter (1=A, 26=Z, 27=AA)
    /// </summary>
    private static string GetColumnLetter(int columnIndex)
    {
        string columnName = string.Empty;
        while (columnIndex > 0)
        {
            columnIndex--;
            columnName = Convert.ToChar('A' + (columnIndex % 26)) + columnName;
            columnIndex /= 26;
        }
        return columnName;
    }

    /// <inheritdoc />
    public OperationResult SetFormulas(IExcelBatch batch, string sheetName, string rangeAddress,
        List<List<object?>>? formulas = null, string? formulasFile = null,
        OverwritePolicy overwritePolicy = OverwritePolicy.RejectNonempty,
        FormulaReferenceStyle referenceStyle = FormulaReferenceStyle.A1)
    {
        ValidateOverwritePolicy(overwritePolicy);
        ValidateFormulaReferenceStyle(referenceStyle);
        // Pass numeric constants as numbers. Parsing their text through Formula
        // can round significant digits or turn a valid number into a string.
        var resolvedFormulas = ParameterTransforms.ResolveFormulaInput(formulas, formulasFile);

        object[,] arrayFormulas = RangeHelpers.PrepareCellMatrix(resolvedFormulas, nameof(formulas), literalText: false, out _);
        var result = new OperationResult { FilePath = batch.WorkbookPath, Action = "set-formulas" };

        return batch.Execute((ctx, ct) =>
        {
            Excel.Range? range = null;
            int originalCalculation = -1;
            bool calculationChanged = false;
            Exception? operationFailure = null;

            try
            {
                range = RangeHelpers.ResolveRange(ctx.Book, sheetName, rangeAddress, out string? specificError);
                if (range == null)
                {
                    throw new InvalidOperationException(specificError ?? RangeHelpers.GetResolveError(sheetName, rangeAddress));
                }

                ValidateMergedCellsForWrite(range, rangeAddress, ct);
                ValidateContentWriteDimensions(range, resolvedFormulas, nameof(formulas), "Formula");
                EnsureDestinationWritable(ctx, range, overwritePolicy, ct);
                ValidateTypedDestinations(range, arrayFormulas, ct);
                ct.ThrowIfCancellationRequested();

                // Calculation suppressed here (not in ExcelWriteGuard) because Data Model ops need it enabled
                originalCalculation = (int)ctx.App.Calculation;
                if (originalCalculation != -4135) // xlCalculationManual
                {
                    ctx.App.Calculation = (Excel.XlCalculation)(-4135);
                    calculationChanged = true;
                }

                // Choose before writing. Retrying a failed write through the legacy API is unsafe.
                if (ctx.Capabilities.SupportsFormula2)
                {
                    if (referenceStyle == FormulaReferenceStyle.R1C1)
                        range.Formula2R1C1 = arrayFormulas;
                    else
                        range.Formula2 = arrayFormulas;
                }
                else
                {
                    if (referenceStyle == FormulaReferenceStyle.R1C1)
                        range.FormulaR1C1 = arrayFormulas;
                    else
                        range.Formula = arrayFormulas;
                }

                result.Success = true;
                return result;
            }
            catch (System.Runtime.InteropServices.COMException comEx) when (comEx.HResult == unchecked((int)0x8007000E))
            {
                // E_OUTOFMEMORY - Excel's misleading error for sheet/range/session issues
                operationFailure = new InvalidOperationException($"Cannot write formulas to range '{rangeAddress}' on sheet '{sheetName}': {comEx.Message}", comEx);
                throw operationFailure;
            }
            catch (Exception ex)
            {
                operationFailure = ex;
                throw;
            }
            finally
            {
                try
                {
                    if (calculationChanged && originalCalculation != -1)
                    {
                        OperationCleanup.Run(() => ctx.App.Calculation = (Excel.XlCalculation)originalCalculation,
                            operationFailure);
                    }
                }
                finally
                {
                    ComUtilities.Release(ref range);
                }
            }
        });
    }

    private static object ReadFormulas(ExcelContext context, Excel.Range range,
        FormulaReferenceStyle referenceStyle = FormulaReferenceStyle.A1) =>
        referenceStyle == FormulaReferenceStyle.R1C1
            ? context.Capabilities.SupportsFormula2 ? range.Formula2R1C1 : range.FormulaR1C1
            : context.Capabilities.SupportsFormula2 ? range.Formula2 : range.Formula;

    private static void ValidateFormulaReferenceStyle(FormulaReferenceStyle referenceStyle)
    {
        if (!Enum.IsDefined(referenceStyle))
            throw new ArgumentOutOfRangeException(nameof(referenceStyle));
    }
}
