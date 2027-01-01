using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Commands.Range;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands.PythonInExcel;

/// <summary>
/// Implementation of Microsoft 365 "Python in Excel" (=PY()) formula commands.
/// </summary>
public sealed class PythonInExcelCommands : IPythonInExcelCommands
{
    private const int NameErrorCode = -2146826259;
    private const string PythonUnavailableErrorMessage =
        "Python in Excel is not available in this Excel session. It requires a licensed Microsoft 365 account "
        + "with the Python in Excel feature enabled and internet access; it is not available with perpetual-license "
        + "Excel (2016/2019/2021/2024) or offline.";

    /// <summary>
    /// Transient result markers returned by Excel while the cloud Python sandbox is still
    /// computing/connecting - not real errors, just "not ready yet".
    /// </summary>
    private static readonly string[] TransientMarkers = ["#BUSY!", "#CONNECT!", "#BLOCKED!"];

    /// <inheritdoc />
    public OperationResult SetFormula(IExcelBatch batch, string sheetName, string rangeAddress, string code, int returnType = 0)
    {
        if (string.IsNullOrWhiteSpace(code))
        {
            throw new ArgumentException("Python code must not be empty.", nameof(code));
        }

        if (returnType is not (0 or 1))
            throw new ArgumentOutOfRangeException(nameof(returnType), returnType,
                "returnType must be 0 (Excel value) or 1 (Python object).");

        var result = new OperationResult { FilePath = batch.WorkbookPath, Action = "set-formula" };

        return batch.Execute((ctx, ct) =>
        {
            Excel.Range? range = null;
            Excel.Range? cells = null;
            Excel.Range? firstCell = null;
            try
            {
                range = RangeHelpers.ResolveRange(ctx.Book, sheetName, rangeAddress, out string? specificError);
                if (range == null)
                {
                    throw new InvalidOperationException(specificError ?? RangeHelpers.GetResolveError(sheetName, rangeAddress));
                }

                // Escape embedded double quotes for the Excel formula string literal (" -> "")
                // The returnType argument (0=Excel Value, 1=Python Object) must always be passed
                // explicitly - omitting it causes a #NAME? error when the formula is set via COM.
                string escapedCode = code.Replace("\"", "\"\"", StringComparison.Ordinal);
                string formula = $"=PY(\"{escapedCode}\",{returnType})";

                range.Formula2 = formula;

                range.Calculate();

                cells = range.Cells;
                firstCell = (Excel.Range)cells[1, 1];
                object? value = firstCell.Value2;
                string displayedText = ((object?)firstCell.Text)?.ToString() ?? string.Empty;
                string storedFormula = ((object?)firstCell.Formula2)?.ToString() ?? formula;
                if (IsPythonInExcelUnavailable(storedFormula, value, displayedText)
                    && RangeCommands.IsNativeError(ctx, firstCell, 1, 1)
                    && Equals(value, (object?)firstCell.Value2))
                {
                    result.Success = false;
                    result.ErrorMessage = PythonUnavailableErrorMessage;
                    return result;
                }

                result.Success = true;
                result.Message = $"Set Python in Excel formula on '{range.Address}'. Use get-result to read the computed value once the cloud Python backend finishes.";
                return result;
            }
            catch (System.Runtime.InteropServices.COMException comEx) when (comEx.HResult == unchecked((int)0x8007000E))
            {
                // E_OUTOFMEMORY - Excel's misleading error for sheet/range/session issues
                throw new InvalidOperationException($"Cannot set Python in Excel formula on range '{rangeAddress}' on sheet '{sheetName}': {comEx.Message}", comEx);
            }
            finally
            {
                ComUtilities.Release(ref firstCell);
                ComUtilities.Release(ref cells);
                ComUtilities.Release(ref range);
            }
        });
    }

    /// <inheritdoc />
    public PythonInExcelResult GetResult(IExcelBatch batch, string sheetName, string rangeAddress, int maxWaitSeconds = 30)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(maxWaitSeconds, 1);

        if (TimeSpan.FromSeconds(maxWaitSeconds) >= batch.OperationTimeout)
        {
            throw new ArgumentOutOfRangeException(
                nameof(maxWaitSeconds),
                maxWaitSeconds,
                $"maxWaitSeconds must be less than the session operation timeout of {batch.OperationTimeout.TotalSeconds:0.###} seconds. " +
                "Reopen the session with a larger timeout (MCP timeout_seconds, CLI --timeout-seconds), or use a shorter wait and call get-result again.");
        }

        var result = new PythonInExcelResult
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

                if (Convert.ToInt64((object)range.CountLarge, System.Globalization.CultureInfo.InvariantCulture) != 1)
                {
                    throw new ArgumentException("The Python result address must identify exactly one cell.", nameof(rangeAddress));
                }

                result.RangeAddress = range.Address;

                string formula = ((object?)range.Formula2)?.ToString() ?? string.Empty;
                result.Formula = formula;

                if (!IsPythonFormula(formula) || (object?)range.HasFormula is not true)
                {
                    result.Success = false;
                    result.ErrorMessage = $"Cell '{result.RangeAddress}' does not contain a Python in Excel (PY()) formula.";
                    return result;
                }

                // Completion detection uses Excel's calculation state plus a per-cell #BUSY! guard -
                // NOT a value-stability guess.
                //
                // Ground truth (verified empirically against current Excel, both visible and headless):
                // while the Microsoft-hosted cloud Python sandbox is still computing, the cell reads back
                // as the #BUSY! placeholder (Range.Value2 == -2146826237) and Application.CalculationState
                // is xlPending/xlCalculating. The moment the real result arrives, Value2 flips to the
                // computed value (or an error code such as #PYTHON!) and CalculationState returns to
                // xlDone. So the cell is "done" precisely when CalculationState == xlDone AND it no longer
                // reads #BUSY!. This is deterministic and does not lock onto a stale placeholder the way
                // the previous value-stability heuristic could.
                //
                // We deliberately do NOT call CalculateFullRebuild() on every poll: re-dispatching the
                // async PY call repeatedly can keep the cell perpetually #BUSY! and prevent convergence.
                // Instead we nudge calculation once (in case the workbook is in manual-calc mode) and then
                // just observe. Thread.Sleep() is used to wait between reads - Application.Wait() was tried
                // previously but hung indefinitely in the non-visible automation context.

                // #BUSY! - the cloud Python call is still in flight (not a real error).
                // XlCalculationState.xlDone (calculation complete).
                const int XlDone = 0;
                const int PollIntervalMs = 500;
                // Consecutive non-busy reads that let us trust the result even if the workbook's
                // application-level CalculationState is held pending by OTHER async cells (e.g. a Power
                // Query or a second PY cell). This keeps convergence dependent primarily on THIS cell.
                const int RequiredNonBusyReads = 3;

                // Nudge calculation once so a manual-calc workbook actually dispatches the async PY call.
                // Harmless if calculation is automatic or already running.
                ctx.App.Calculate();

                // Read the static return type from the formula, even when Excel has
                // not repainted the cell. Python objects can have an error-shaped Value2.
                int formulaReturnType = System.Text.RegularExpressions.Regex.IsMatch(formula, @",\s*1\s*\)\s*$") ? 1 : 0;
                object? value = null;
                string text = string.Empty;
                int nonBusyReads = 0;
                bool converged = false;
                int? errorCode = null;
                bool nativeError = false;
                // Last state observed by the poll loop, used to build an accurate timeout diagnostic
                // instead of hard-coding a "#BUSY!" assumption (the cell can also stall on #CONNECT! or
                // #BLOCKED!, or read a settled value while the application is still calculating).
                int calcState = XlDone;
                string lastMarker = string.Empty;

                var timeout = TimeSpan.FromSeconds(maxWaitSeconds);
                var elapsed = System.Diagnostics.Stopwatch.StartNew();
                do
                {
                    ct.ThrowIfCancellationRequested();
                    value = range.Value2;
                    text = ((object?)range.Text)?.ToString() ?? string.Empty;
                    calcState = (int)ctx.App.CalculationState;

                    // A plain number can equal an Excel error code, and literal text or
                    // formatting can mimic a cloud status. Test the actual cell type.
                    bool unavailable = IsPythonInExcelUnavailable(formula, value, text);
                    int markerIndex = Array.IndexOf(TransientMarkers, text);
                    bool candidate = ExcelErrorMapper.TryNormalizeErrorCode(value, out int code) && code < 0;
                    bool checkType = unavailable || candidate || markerIndex >= 0;
                    nativeError = checkType && RangeCommands.IsNativeError(ctx, range, 1, 1);
                    // The async result may have changed between Value2 and IsError.
                    // Even equal numbers can be an error (Int32) followed by a value (Double).
                    if (checkType && !Equals(value, (object?)range.Value2))
                    {
                        nonBusyReads = 0;
                        lastMarker = string.Empty;
                        Thread.Sleep(50);
                        continue;
                    }

                    if (nativeError && unavailable)
                    {
                        result.Success = false;
                        result.ErrorMessage = PythonUnavailableErrorMessage;
                        return result;
                    }

                    errorCode = candidate && (nativeError || formulaReturnType == 1) ? code : null;
                    // A localized or narrow cell may not display the canonical marker.
                    if (nativeError && candidate && ExcelErrorMapper.TryGet(code, out var error))
                        markerIndex = Array.IndexOf(TransientMarkers, error.Name);
                    lastMarker = nativeError && markerIndex >= 0 ? TransientMarkers[markerIndex] : string.Empty;
                    bool cellBusy = lastMarker.Length != 0;
                    nonBusyReads = cellBusy ? 0 : nonBusyReads + 1;

                    // Done when this cell is no longer #BUSY! and either the application has finished
                    // calculating or the cell has read a settled (non-busy) value across several
                    // consecutive polls (guards against unrelated pending async cells).
                    if (!cellBusy && (calcState == XlDone || nonBusyReads >= RequiredNonBusyReads))
                    {
                        converged = true;
                        break;
                    }

                    Thread.Sleep(PollIntervalMs);
                }
                while (elapsed.Elapsed < timeout);

                if (!converged)
                {
                    // Deadline reached without a settled result. Report exactly what was last observed
                    // (the transient marker if any, plus the application calculation state) so callers
                    // can distinguish a cold-start #BUSY! stall from a #CONNECT!/#BLOCKED! condition or a
                    // still-pending calculation, rather than always blaming #BUSY!.
                    string observed = lastMarker.Length > 0
                        ? $"the cell still reads as {lastMarker}"
                        : calcState != XlDone
                            ? "the workbook is still calculating"
                            : "the result did not settle";
                    result.Success = false;
                    result.ErrorMessage = $"Python in Excel result did not finish within {maxWaitSeconds}s ({observed}). The Microsoft-hosted Python backend may be under cold-start load - call get-result again, or increase maxWaitSeconds.";
                    return result;
                }

                if (errorCode is { } observedCode)
                {
                    PopulateErrorResult(result, observedCode, formulaReturnType, text, nativeError);
                }
                else
                {
                    result.Success = true;
                    result.Value = value;
                }

                return result;
            }
            catch (System.Runtime.InteropServices.COMException comEx) when (comEx.HResult == unchecked((int)0x8007000E))
            {
                // E_OUTOFMEMORY - Excel's misleading error for sheet/range/session issues
                throw new InvalidOperationException($"Cannot read Python in Excel result from range '{rangeAddress}' on sheet '{sheetName}': {comEx.Message}", comEx);
            }
            finally
            {
                ComUtilities.Release(ref range);
            }
        });
    }

    private static void PopulateErrorResult(
        PythonInExcelResult result,
        int errorCode,
        int formulaReturnType,
        string displayedText,
        bool nativeError)
    {
        bool known = ExcelErrorMapper.TryGet(errorCode, out var error);
        bool displaysExcelFormulaError = known && error.IsExcelFormulaError
            && string.Equals(displayedText.Trim(), error.Name, StringComparison.OrdinalIgnoreCase);

        if (formulaReturnType == 1 && !nativeError && !displaysExcelFormulaError)
        {
            // A rich data type can share the #VALUE! code. Preserve the object unless
            // the worksheet or the displayed formula error confirms an actual error.
            result.Success = true;
            result.IsPythonObject = true;
            result.TypeName = !string.IsNullOrEmpty(displayedText) && displayedText.Any(char.IsLetter)
                ? displayedText
                : null;
            result.Message = "Cell holds a Python Object (rich data type such as a DataFrame). "
                + "Value2 cannot expose rich Python object data via COM automation - set returnType=0 "
                + "(Excel Value) instead if you need to read the underlying data.";
        }
        else if (known && errorCode != ExcelErrorMapper.PythonErrorCode)
        {
            result.Success = false;
            result.ErrorMessage = ExcelErrorMapper.GetMessage(errorCode);
        }
        else
        {
            // Excel can surface a Python exception in either return mode.
            result.Success = false;
            result.IsPythonError = true;
            result.ErrorMessage = ExcelErrorMapper.GetMessage(ExcelErrorMapper.PythonErrorCode);
        }
    }

    private static bool IsPythonFormula(string formula)
    {
        var normalized = formula.AsSpan().TrimStart();
        return normalized.StartsWith("=PY(", StringComparison.OrdinalIgnoreCase)
            || normalized.StartsWith("=_xlfn.PY(", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Identifies Excel's unavailable-function response without confusing unrelated #NAME? errors
    /// or transient Python cloud markers with a missing Python in Excel capability.
    /// </summary>
    internal static bool IsPythonInExcelUnavailable(string formula, object? value, string displayedText)
    {
        return IsPythonFormula(formula)
            && (ExcelErrorMapper.TryNormalizeErrorCode(value, out int errorCode) && ExcelErrorMapper.TryGet(errorCode, out _)
                ? errorCode == NameErrorCode
                : string.Equals(displayedText, "#NAME?", StringComparison.Ordinal));
    }
}
