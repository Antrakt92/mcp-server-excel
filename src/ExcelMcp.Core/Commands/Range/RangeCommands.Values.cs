using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;


namespace Sbroenne.ExcelMcp.Core.Commands.Range;

/// <summary>
/// Range value operations (get/set values as 2D arrays)
/// </summary>
public partial class RangeCommands
{
    /// <inheritdoc />
    public RangeValueResult GetValues(IExcelBatch batch, string sheetName, string rangeAddress)
    {
        var result = new RangeValueResult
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

                ReadValueGrid(ctx, range, result, ct);

                result.Success = true;
                return result;
            }
            catch (System.Runtime.InteropServices.COMException comEx) when (comEx.HResult == unchecked((int)0x8007000E))
            {
                // E_OUTOFMEMORY - Excel's misleading error for sheet/range/session issues
                throw new InvalidOperationException($"Cannot read range '{rangeAddress}' on sheet '{sheetName}': {comEx.Message}", comEx);
            }
            finally
            {
                ComUtilities.Release(ref range);
            }
        });
    }

    private static string GetReturnedFormula(object? formula)
    {
        string text = formula?.ToString() ?? string.Empty;
        return text.StartsWith('=') ? text : string.Empty;
    }

    /// <inheritdoc />
    public OperationResult SetValues(IExcelBatch batch, string sheetName, string rangeAddress, List<List<object?>>? values = null, string? valuesFile = null, OverwritePolicy overwritePolicy = OverwritePolicy.RejectNonempty, bool literalText = false)
    {
        ValidateOverwritePolicy(overwritePolicy);
        // Resolve values from inline parameter or file
        var resolvedValues = ParameterTransforms.ResolveValuesOrFile(values, valuesFile, literalText: literalText);

        object[,] arrayValues = RangeHelpers.PrepareCellMatrix(resolvedValues, nameof(values), literalText, out int formulaCount);
        var setResult = new OperationResult { FilePath = batch.WorkbookPath, Action = "set-values" };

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
                ValidateContentWriteDimensions(range, resolvedValues, nameof(values), "Value");
                EnsureDestinationWritable(ctx, range, overwritePolicy, ct);
                if (!literalText)
                    ValidateTypedDestinations(range, arrayValues, ct);

                ct.ThrowIfCancellationRequested();

                // Data Model operations need calculation enabled outside the write.
                originalCalculation = (int)ctx.App.Calculation;
                if (originalCalculation != -4135) // xlCalculationManual
                {
                    ctx.App.Calculation = (Excel.XlCalculation)(-4135);
                    calculationChanged = true;
                }

                if (formulaCount > 0)
                {
                    // A mixed array preserves the constants alongside the formulas (issue #1065).
                    if (ctx.Capabilities.SupportsFormula2)
                        range.Formula2 = arrayValues;
                    else
                        range.Formula = arrayValues;

                    setResult.Message = $"Wrote {formulaCount} formula(s); other cells kept as values";
                }
                else
                {
                    range.Value2 = arrayValues;
                }

                setResult.Success = true;
                return setResult;
            }
            catch (System.Runtime.InteropServices.COMException comEx) when (comEx.HResult == unchecked((int)0x8007000E))
            {
                // E_OUTOFMEMORY - Excel's misleading error for sheet/range/session issues
                operationFailure = new InvalidOperationException($"Cannot write to range '{rangeAddress}' on sheet '{sheetName}': {comEx.Message}", comEx);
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

    // Excel accepts formula/date strings in Text cells without converting them.
    // Check uniform rectangles in one call. Mixed formats are common across columns.
    internal static void ValidateTypedDestinations(Excel.Range range, object[,] values, CancellationToken ct)
    {
        static bool NeedsConversion(object value) => value is string text &&
            (text.StartsWith('=') || text.Length == 10 && text[4] == '-' && text[7] == '-' &&
                DateOnly.TryParseExact(text, "yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture,
                    System.Globalization.DateTimeStyles.None, out _));

        CheckBlock(range, 1, 1, values.GetLength(0), values.GetLength(1));

        void CheckBlock(Excel.Range block, int top, int left, int height, int width)
        {
            ct.ThrowIfCancellationRequested();
            for (int r = top; r < top + height; r++)
            {
                for (int c = left; c < left + width; c++)
                {
                    if (!NeedsConversion(values[r, c])) continue;
                    if ((object?)block.NumberFormat is string format)
                    {
                        if (format == "@")
                            throw TextFormatConflict(GetColumnLetter(block.Column + c - left) + (block.Row + r - top));
                        return;
                    }

                    // Only split a mixed block containing a cell that needs conversion.
                    if (height == 1 && width == 1)
                        throw new InvalidOperationException($"Excel did not return a number format for {block.Address}.");
                    int firstHeight = width > 1 ? height : height / 2;
                    int firstWidth = width > 1 ? width / 2 : 1;
                    int rowOffset = width > 1 ? 0 : firstHeight;
                    int columnOffset = width > 1 ? firstWidth : 0;
                    Excel.Range? first = null;
                    Excel.Range? anchor = null;
                    Excel.Range? second = null;
                    try
                    {
                        first = block.Resize[firstHeight, firstWidth];
                        CheckBlock(first, top, left, firstHeight, firstWidth);
                        anchor = block[rowOffset + 1, columnOffset + 1];
                        second = anchor.Resize[height - rowOffset, width - columnOffset];
                        CheckBlock(second, top + rowOffset, left + columnOffset, height - rowOffset, width - columnOffset);
                    }
                    finally
                    {
                        ComUtilities.Release(ref second);
                        ComUtilities.Release(ref anchor);
                        ComUtilities.Release(ref first);
                    }
                    return;
                }
            }
        }
    }

    private static ArgumentException TextFormatConflict(string address) =>
        new($"Cell {address} uses Excel's Text format (@). Choose a different format before entering a formula or ISO date, or request literal text.");

    private static void ValidateMergedCellsForWrite(
        Excel.Range range,
        string requestedRangeAddress,
        CancellationToken cancellationToken)
    {
        object? mergeCells = range.MergeCells;
        bool? isMergedState = RangeMergeDiscovery.GetMergeCellsState(mergeCells);
        if (isMergedState == false)
        {
            return;
        }

        if (isMergedState == true && Convert.ToInt64((object)range.CountLarge, System.Globalization.CultureInfo.InvariantCulture) == 1)
        {
            Excel.Range? mergeArea = null;
            try
            {
                mergeArea = range.MergeArea;
                if (range.Row == mergeArea.Row && range.Column == mergeArea.Column)
                {
                    return;
                }

                ThrowMergedCellWriteError(
                    requestedRangeAddress,
                    [mergeArea.Address[true, true]]);
            }
            finally
            {
                ComUtilities.Release(ref mergeArea);
            }
        }

        var mergedRanges = RangeMergeDiscovery.CollectMergedRanges(
            range,
            isMergedState,
            cancellationToken);
        if (mergedRanges.Count > 0)
        {
            ThrowMergedCellWriteError(requestedRangeAddress, mergedRanges);
        }
    }

    private static void ThrowMergedCellWriteError(
        string requestedRangeAddress,
        List<string> mergedRanges)
    {
        string rangeLabel = mergedRanges.Count == 1 ? "Merged range" : "Merged ranges";
        throw new OperationFailureException(
            OperationFailureCategory.Conflict,
            $"Cannot write to range '{requestedRangeAddress}' because the write intersects merged cells. " +
            $"{rangeLabel}: {string.Join(", ", mergedRanges)}. " +
            "Write only to each merged range's top-left cell, or unmerge the affected range before writing.");
    }

    /// <summary>
    /// Validates that every row in a 2D payload matches the target range width before COM indexing.
    /// </summary>
    private static void ValidateRectangularRowWidths<T>(List<List<T>> rows, int expectedColumnCount, string parameterName, string itemType)
    {
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++)
        {
            if (rows[rowIndex].Count != expectedColumnCount)
            {
                throw new ArgumentException(
                    $"{itemType} array row {rowIndex + 1} column count ({rows[rowIndex].Count}) doesn't match range column count ({expectedColumnCount})",
                    parameterName);
            }
        }
    }
}
