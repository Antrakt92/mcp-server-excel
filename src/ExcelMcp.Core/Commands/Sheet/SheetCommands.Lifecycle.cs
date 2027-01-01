using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands;

/// <summary>
/// Worksheet lifecycle operations (List, Create, Rename, Copy, Delete)
/// </summary>
public partial class SheetCommands
{
    /// <inheritdoc />
    public WorksheetListResult List(IExcelBatch batch, string? filePath = null)
    {
        var result = new WorksheetListResult { FilePath = filePath ?? batch.WorkbookPath };

        return batch.Execute((ctx, ct) =>
        {
            // Get the workbook to list from
            Excel.Workbook workbook = filePath != null ? batch.GetWorkbook(filePath) : ctx.Book;

            Excel.Sheets? sheets = null;
            try
            {
                sheets = workbook.Worksheets;
                for (int i = 1; i <= sheets.Count; i++)
                {
                    Excel.Worksheet? sheet = null;
                    try
                    {
                        sheet = (Excel.Worksheet)sheets[i];
                        result.Worksheets.Add(new WorksheetInfo
                        {
                            Name = sheet.Name,
                            Index = i,
                            Visible = Convert.ToInt32((object)sheet.Visible, System.Globalization.CultureInfo.InvariantCulture) == -1
                        });
                    }
                    finally
                    {
                        ComUtilities.Release(ref sheet);
                    }
                }
                result.Success = true;
                return result;
            }
            finally
            {
                ComUtilities.Release(ref sheets);
            }
        });
    }

    /// <inheritdoc />
    public OperationResult Create(IExcelBatch batch, string sheetName, string? filePath = null)
    {
        ValidateNewSheetName(sheetName);
        return batch.Execute((ctx, ct) =>
        {
            // Get the workbook to create sheet in
            Excel.Workbook workbook = filePath != null ? batch.GetWorkbook(filePath) : ctx.Book;

            Excel.Sheets? sheets = null;
            Excel.Worksheet? newSheet = null;
            try
            {
                EnsureStructureEditable(workbook, "add a worksheet");
                EnsureSheetNameAvailable(workbook, sheetName, ct);
                sheets = workbook.Worksheets;
                newSheet = (Excel.Worksheet)sheets.Add();
                var addedSheetCurrentName = newSheet.Name;
                SetSheetNameWithContext(newSheet, sheetName, addedSheetCurrentName, isNewSheet: true);
                return new OperationResult { Success = true, FilePath = batch.WorkbookPath };
            }
            finally
            {
                ComUtilities.Release(ref newSheet);
                ComUtilities.Release(ref sheets);
            }
        });
    }

    /// <inheritdoc />
    public OperationResult Rename(IExcelBatch batch, string oldName, string newName)
    {
        ValidateNewSheetName(newName);
        return batch.Execute((ctx, ct) =>
        {
            Excel.Worksheet? sheet = null;
            try
            {
                sheet = ComUtilities.FindSheet(ctx.Book, oldName);
                if (sheet == null)
                {
                    throw new InvalidOperationException($"Sheet '{oldName}' not found.");
                }
                var currentName = sheet.Name;
                if (!string.Equals(currentName, newName, StringComparison.Ordinal))
                {
                    EnsureStructureEditable(ctx.Book, "rename a worksheet");
                    EnsureSheetNameAvailable(ctx.Book, newName, ct, currentName);
                    SetSheetNameWithContext(sheet, newName, currentName, isNewSheet: false);
                }
                return new OperationResult { Success = true, FilePath = batch.WorkbookPath };
            }
            finally
            {
                ComUtilities.Release(ref sheet);
            }
        });
    }

    /// <inheritdoc />
    public OperationResult Copy(IExcelBatch batch, string sourceName, string targetName)
    {
        ValidateNewSheetName(targetName);
        return batch.Execute((ctx, ct) =>
        {
            Excel.Worksheet? sourceSheet = null;
            Excel.Sheets? sheets = null;
            Excel.Worksheet? lastSheet = null;
            Excel.Worksheet? copied = null;
            try
            {
                sourceSheet = ComUtilities.FindSheet(ctx.Book, sourceName);
                if (sourceSheet == null)
                {
                    throw new InvalidOperationException($"Sheet '{sourceName}' not found.");
                }
                EnsureStructureEditable(ctx.Book, "copy a worksheet");
                EnsureSheetNameAvailable(ctx.Book, targetName, ct);
                sheets = ctx.Book.Worksheets;
                lastSheet = (Excel.Worksheet)sheets.Item[sheets.Count];
                copied = CopyWorksheet(sourceSheet, ctx.Book, lastSheet, before: false, targetName, ct);
                return new OperationResult { Success = true, FilePath = batch.WorkbookPath };
            }
            finally
            {
                ComUtilities.Release(ref copied);
                ComUtilities.Release(ref lastSheet);
                ComUtilities.Release(ref sheets);
                ComUtilities.Release(ref sourceSheet);
            }
        });
    }

    // The caller owns the returned worksheet and must release it on this STA.
    private static Excel.Worksheet CopyWorksheet(
        Excel.Worksheet source, Excel.Workbook destination, object anchor,
        bool before, string? targetName, CancellationToken cancellationToken)
    {
        Excel.Sheets? worksheets = null;
        Excel.Worksheet? copied = null;
        var existing = new HashSet<Excel.Worksheet>(ReferenceEqualityComparer.Instance);
        try
        {
            worksheets = destination.Worksheets;
            int count = worksheets.Count;
            // Excel can insert after the last visible tab when the requested anchor is hidden.
            // Keep the original worksheet identities alive even if Excel chooses the copy's name.
            for (int index = 1; index <= count; index++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                Excel.Worksheet? worksheet = null;
                try
                {
                    worksheet = (Excel.Worksheet)worksheets[index];
                    if (!existing.Add(worksheet))
                        throw new InvalidOperationException("Excel returned a worksheet twice while preparing the copy.");
                    worksheet = null;
                }
                finally { ComUtilities.Release(ref worksheet); }
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (before)
                source.Copy(Before: anchor);
            else
                source.Copy(After: anchor);

            int expected = count + 1;
            VerifyWorksheetCount(worksheets, expected, "destination");
            string copiedName;
            try
            {
                copied = FindCopiedWorksheet(worksheets, existing, expected);
                copiedName = copied.Name;
            }
            catch (Exception ex)
            {
                throw new OperationCompletionUnconfirmedException(
                    "Could not identify the copied worksheet. Inspect the destination workbook before retrying.", ex);
            }
            if (targetName is not null)
                SetSheetNameWithContext(copied, targetName, copiedName, isNewSheet: true);

            var result = copied;
            copied = null;
            return result;
        }
        finally
        {
            ComUtilities.Release(ref copied);
            foreach (var original in existing.Reverse())
            {
                Excel.Worksheet? worksheet = original;
                ComUtilities.Release(ref worksheet);
            }
            ComUtilities.Release(ref worksheets);
        }
    }

    private static Excel.Worksheet FindCopiedWorksheet(
        Excel.Sheets worksheets, HashSet<Excel.Worksheet> existing, int count)
    {
        Excel.Worksheet? copied = null;
        try
        {
            for (int index = 1; index <= count; index++)
            {
                Excel.Worksheet? worksheet = null;
                try
                {
                    worksheet = (Excel.Worksheet)worksheets[index];
                    if (existing.Contains(worksheet))
                        continue;
                    if (copied is not null)
                        throw new InvalidOperationException("Excel returned more than one new worksheet.");
                    copied = worksheet;
                    worksheet = null;
                }
                finally { ComUtilities.Release(ref worksheet); }
            }

            var result = copied ?? throw new InvalidOperationException("Excel did not return the copied worksheet.");
            copied = null;
            return result;
        }
        finally { ComUtilities.Release(ref copied); }
    }

    private static void SetSheetNameWithContext(
        Excel.Worksheet sheet, string name, string existingName, bool isNewSheet)
    {
        try
        {
            sheet.Name = name;
        }
        catch (System.Runtime.InteropServices.COMException namingError)
        {
            var message = isNewSheet
                ? $"Excel rejected worksheet name '{name}'. The new worksheet '{existingName}' remains in the workbook; inspect it and remove it if appropriate."
                : $"Excel rejected worksheet name '{name}'. Worksheet '{existingName}' was not renamed.";
            throw new InvalidOperationException(message, namingError);
        }
    }

    private static void EnsureStructureEditable(Excel.Workbook workbook, string operation, string subject = "Workbook")
    {
        if (workbook.ProtectStructure)
            throw new OperationFailureException(OperationFailureCategory.Permissions,
                $"{subject} structure is protected. Excel cannot {operation} until the owner unprotects the structure.");
    }

    internal static void ValidateNewSheetName(string name)
    {
        if (string.IsNullOrWhiteSpace(name) ||
            name.Length > 31 ||
            name.AsSpan().IndexOfAny(":\\/?*[]".AsSpan()) >= 0 ||
            name.StartsWith('\'') ||
            name.EndsWith('\'') ||
            string.Equals(name, "History", StringComparison.OrdinalIgnoreCase))
        {
            throw new ArgumentException(
                "Worksheet names must be nonblank, contain at most 31 characters, not be 'History', " +
                "not contain : \\ / ? * [ ], and not begin or end with an apostrophe.",
                nameof(name));
        }
    }

    internal static void EnsureSheetNameAvailable(
        Excel.Workbook workbook, string name, CancellationToken cancellationToken, string? currentName = null)
    {
        Excel.Sheets? sheets = null;
        try
        {
            sheets = workbook.Sheets;
            for (var index = 1; index <= sheets.Count; index++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                object? candidate = null;
                try
                {
                    candidate = sheets.Item[index];
                    var existingName = candidate switch
                    {
                        Excel.Worksheet worksheet => worksheet.Name,
                        Excel.Chart chart => chart.Name,
                        _ => throw new InvalidOperationException("Excel returned an unsupported sheet type during name validation.")
                    };
                    if (string.Equals(existingName, name, StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(existingName, currentName, StringComparison.Ordinal))
                    {
                        throw new InvalidOperationException($"Sheet '{name}' already exists.");
                    }
                }
                finally { ComUtilities.Release(ref candidate); }
            }
        }
        finally { ComUtilities.Release(ref sheets); }
    }

    /// <inheritdoc />
    public OperationResult Delete(IExcelBatch batch, string sheetName)
    {
        return batch.Execute((ctx, ct) =>
        {
            Excel.Worksheet? sheet = null;
            var restoreVisibility = false;
            try
            {
                sheet = ComUtilities.FindSheet(ctx.Book, sheetName);
                if (sheet == null)
                {
                    throw new InvalidOperationException($"Sheet '{sheetName}' not found.");
                }
                ct.ThrowIfCancellationRequested();
                EnsureStructureEditable(ctx.Book, "delete a worksheet");
                // Excel rejects Delete on a VeryHidden worksheet until it is made visible.
                restoreVisibility = sheet.Visible == Excel.XlSheetVisibility.xlSheetVeryHidden;
                if (restoreVisibility)
                {
                    sheet.Visible = Excel.XlSheetVisibility.xlSheetVisible;
                    ct.ThrowIfCancellationRequested();
                }
                sheet.Delete();
                // Excel's COM interop drops the Boolean result when the confirmation is cancelled.
                bool originalStillPresent;
                try
                {
                    originalStillPresent = ContainsWorksheet(ctx.Book, sheet);
                }
                catch (Exception ex)
                {
                    throw new OperationCompletionUnconfirmedException(
                        $"Could not confirm that Excel deleted worksheet '{sheetName}'. Inspect the workbook before retrying.", ex);
                }
                if (originalStillPresent)
                {
                    throw new InvalidOperationException($"Excel did not delete worksheet '{sheetName}'. The original worksheet is still present.");
                }
                return new OperationResult { Success = true, FilePath = batch.WorkbookPath };
            }
            catch (Exception failure) when (restoreVisibility && sheet is not null)
            {
                OperationCleanup.Run(() =>
                {
                    if (!ContainsWorksheet(ctx.Book, sheet))
                        return;
                    if (sheet.Visible != Excel.XlSheetVisibility.xlSheetVeryHidden)
                        sheet.Visible = Excel.XlSheetVisibility.xlSheetVeryHidden;
                    if (sheet.Visible != Excel.XlSheetVisibility.xlSheetVeryHidden)
                        throw new InvalidOperationException($"Could not restore the visibility of worksheet '{sheetName}'.");
                }, failure);
                throw;
            }
            finally
            {
                ComUtilities.Release(ref sheet);
            }
        });
    }

    private static bool ContainsWorksheet(Excel.Workbook workbook, Excel.Worksheet target)
    {
        Excel.Sheets? sheets = null;
        try
        {
            sheets = workbook.Worksheets;
            var count = sheets.Count;
            for (var index = 1; index <= count; index++)
            {
                Excel.Worksheet? candidate = null;
                try
                {
                    candidate = (Excel.Worksheet)sheets[index];
                    if (ReferenceEquals(candidate, target))
                    {
                        return true;
                    }
                }
                finally { ComUtilities.Release(ref candidate); }
            }
            return false;
        }
        finally { ComUtilities.Release(ref sheets); }
    }

    /// <inheritdoc />
    public OperationResult Move(IExcelBatch batch, string sheetName, string? beforeSheet = null, string? afterSheet = null)
    {
        bool hasBefore = !string.IsNullOrWhiteSpace(beforeSheet);
        bool hasAfter = !string.IsNullOrWhiteSpace(afterSheet);
        if (hasBefore && hasAfter)
        {
            throw new ArgumentException("Cannot specify both beforeSheet and afterSheet");
        }

        return batch.Execute((ctx, ct) =>
        {
            Excel.Worksheet? sheet = null;
            Excel.Worksheet? targetSheet = null;
            Excel.Sheets? sheets = null;
            object? lastTab = null;
            try
            {
                sheet = ComUtilities.FindSheet(ctx.Book, sheetName);
                if (sheet == null)
                {
                    throw new InvalidOperationException($"Sheet '{sheetName}' not found.");
                }

                // If no position specified, move to end
                if (!hasBefore && !hasAfter)
                {
                    sheets = ctx.Book.Sheets;
                    lastTab = sheets[sheets.Count];
                    if (!ReferenceEquals(sheet, lastTab))
                    {
                        EnsureStructureEditable(ctx.Book, "move a worksheet");
                        sheet.Move(After: lastTab);
                    }
                }
                else
                {
                    // Find target sheet for positioning
                    string targetName = hasBefore ? beforeSheet! : afterSheet!;
                    targetSheet = ComUtilities.FindSheet(ctx.Book, targetName);
                    if (targetSheet == null)
                    {
                        throw new InvalidOperationException($"Target sheet '{targetName}' not found.");
                    }

                    // Worksheet.Index counts all tabs, including intervening chart sheets.
                    if (!ReferenceEquals(sheet, targetSheet) && sheet.Index != targetSheet.Index + (hasBefore ? -1 : 1))
                    {
                        EnsureStructureEditable(ctx.Book, "move a worksheet");
                        if (hasBefore)
                            sheet.Move(Before: targetSheet);
                        else
                            sheet.Move(After: targetSheet);
                    }
                }
                return new OperationResult { Success = true, FilePath = batch.WorkbookPath };
            }
            finally
            {
                ComUtilities.Release(ref lastTab);
                ComUtilities.Release(ref sheets);
                ComUtilities.Release(ref targetSheet);
                ComUtilities.Release(ref sheet);
            }
        });
    }

    // === ATOMIC CROSS-FILE OPERATIONS ===

    private static (string Source, string Target) ValidateCrossFilePaths(string sourceFile, string targetFile)
    {
        var source = FilePathValidation.NormalizeAbsoluteWindowsPath(sourceFile);
        var target = FilePathValidation.NormalizeAbsoluteWindowsPath(targetFile);
        // Workbooks.Open can instantiate a new workbook from a template instead of
        // opening the requested file for editing. A save would not commit that transfer.
        if (IsTemplate(source) || IsTemplate(target))
            throw new ArgumentException("Cross-file transfers require saved workbooks. Open the template and save a workbook first.");
        if (!File.Exists(source))
            throw new FileNotFoundException($"Source file not found: {source}");
        if (!File.Exists(target))
            throw new FileNotFoundException($"Target file not found: {target}");
        return (source, target);

        static bool IsTemplate(string path) => Path.GetExtension(path).ToUpperInvariant() is ".XLT" or ".XLTX" or ".XLTM";
    }

    private static void VerifyWorksheetCount(Excel.Sheets worksheets, int expected, string role)
    {
        try
        {
            int observed = worksheets.Count;
            if (observed != expected)
                throw new InvalidOperationException($"Expected a {role} worksheet count of {expected}, but Excel reported {observed}.");
        }
        catch (Exception ex)
        {
            throw new OperationCompletionUnconfirmedException(
                $"Could not confirm the {role} worksheet count after the transfer. Inspect each affected workbook before retrying.", ex);
        }
    }

    internal static bool CanTransferVbaTo(Excel.XlFileFormat format) =>
        format is Excel.XlFileFormat.xlOpenXMLWorkbookMacroEnabled or Excel.XlFileFormat.xlExcel12
            or Excel.XlFileFormat.xlExcel8 or Excel.XlFileFormat.xlWorkbookNormal;

    private static void EnsureCrossFileTargetFormat(Excel.Workbook source, Excel.Workbook target, string targetFile)
    {
        // Excel can report a successful Save after writing only the active sheet.
        // Check the open target's format before changing either workbook.
        var format = target.FileFormat;
        // HasVBProject does not inspect protected code or require trust in the VBA object model.
        if (!CanTransferVbaTo(format) && source.HasVBProject)
        {
            throw new OperationFailureException(OperationFailureCategory.InvalidInput,
                "The source contains a VBA project. A macro-free or unrecognized target could lose worksheet code. " +
                "Use a macro-enabled workbook such as XLSM. No worksheet was copied or moved.");
        }
        if (format is Excel.XlFileFormat.xlCSV or Excel.XlFileFormat.xlCSVUTF8 or
            Excel.XlFileFormat.xlCSVWindows or Excel.XlFileFormat.xlCSVMac or Excel.XlFileFormat.xlCSVMSDOS or
            Excel.XlFileFormat.xlCurrentPlatformText or Excel.XlFileFormat.xlUnicodeText or
            Excel.XlFileFormat.xlTextWindows or Excel.XlFileFormat.xlTextMac or Excel.XlFileFormat.xlTextMSDOS or
            Excel.XlFileFormat.xlTextPrinter or Excel.XlFileFormat.xlDIF or Excel.XlFileFormat.xlSYLK or
            Excel.XlFileFormat.xlDBF2 or Excel.XlFileFormat.xlDBF3 or Excel.XlFileFormat.xlDBF4)
        {
            throw new OperationFailureException(OperationFailureCategory.InvalidInput,
                $"The target '{Path.GetFileName(targetFile)}' uses format '{format}', which cannot store multiple worksheets. " +
                "No worksheet was copied or moved. Choose an existing workbook that supports multiple worksheets.");
        }
    }

    /// <inheritdoc />
    public SheetCopyToFileResult CopyToFile(string sourceFile, string sourceSheet, string targetFile, string? targetSheetName = null, string? beforeSheet = null, string? afterSheet = null)
    {
        if (targetSheetName is not null)
        {
            ValidateNewSheetName(targetSheetName);
        }

        // Validate positioning parameters
        if (!string.IsNullOrWhiteSpace(beforeSheet) && !string.IsNullOrWhiteSpace(afterSheet))
        {
            throw new ArgumentException("Cannot specify both beforeSheet and afterSheet. Choose one or neither.");
        }

        var (normalizedSource, normalizedTarget) = ValidateCrossFilePaths(sourceFile, targetFile);
        if (string.Equals(normalizedSource, normalizedTarget, StringComparison.OrdinalIgnoreCase))
        {
            throw new ArgumentException("Source and target files must be different. For same-file copy, use the 'copy' action.");
        }

        // Create a batch with both files open in the same Excel instance
        using var batch = ExcelSession.BeginWorksheetTransfer(normalizedSource, normalizedTarget);
        WorkbookAccessGuard.EnsureWritable(batch, normalizedTarget);

        return batch.Execute((ctx, ct) =>
        {
            Excel.Workbook? sourceWb = null;
            Excel.Workbook? targetWb = null;
            Excel.Worksheet? sourceSheetObj = null;
            Excel.Sheets? targetSheets = null;
            object? targetPositionSheet = null;
            Excel.Worksheet? copied = null;

            try
            {
                // Get both workbooks from the batch
                sourceWb = batch.GetWorkbook(normalizedSource);
                targetWb = batch.GetWorkbook(normalizedTarget);
                EnsureCrossFileTargetFormat(sourceWb, targetWb, normalizedTarget);

                // Find source sheet
                sourceSheetObj = ComUtilities.FindSheet(sourceWb, sourceSheet);
                if (sourceSheetObj == null)
                {
                    throw new InvalidOperationException($"Source sheet '{sourceSheet}' not found in '{Path.GetFileName(sourceFile)}'");
                }

                EnsureStructureEditable(targetWb, "copy a worksheet", "Target workbook");
                if (targetSheetName is not null)
                {
                    EnsureSheetNameAvailable(
                        targetWb, targetSheetName, ct);
                }

                bool before = !string.IsNullOrWhiteSpace(beforeSheet);
                string? anchorName = before ? beforeSheet : afterSheet;
                if (!string.IsNullOrWhiteSpace(anchorName))
                {
                    targetPositionSheet = ComUtilities.FindSheet(targetWb, anchorName);
                    if (targetPositionSheet == null)
                    {
                        throw new InvalidOperationException($"Target sheet '{anchorName}' not found in '{Path.GetFileName(targetFile)}'");
                    }
                }
                else
                {
                    // The last tab can be a chart sheet.
                    targetSheets = targetWb.Sheets;
                    targetPositionSheet = targetSheets[targetSheets.Count];
                }

                var originalTarget = WorkbookLocation.Normalize(targetWb.FullName);
                copied = CopyWorksheet(sourceSheetObj, targetWb, targetPositionSheet, before, targetSheetName, ct);

                // Save the target workbook (source unchanged, only target modified)
                try
                {
                    batch.SaveTrackedWorkbook(targetWb, targetFile, ct);
                }
                catch (InvalidOperationException ex)
                {
                    throw new InvalidOperationException(
                        "Worksheet copy changed the target in memory, but its save was not confirmed. " +
                        "Inspect the reported partial state and any recovery session before retrying. " +
                        ex.Message, ex);
                }

                try
                {
                    var savedTarget = WorkbookLocation.Normalize(targetWb.FullName);
                    // For a synced local workbook Excel may consistently report a cloud URL.
                    bool remote = WorkbookLocation.IsRemote(savedTarget);
                    bool sameTarget = string.Equals(
                        remote ? originalTarget : normalizedTarget, savedTarget, StringComparison.OrdinalIgnoreCase)
                        || !remote && WorkbookLocation.MatchesReportedLocation(normalizedTarget, savedTarget);
                    if (!sameTarget || !ContainsWorksheet(targetWb, copied))
                        throw new InvalidOperationException("The destination workbook or copied worksheet changed.");

                    string savedName = copied.Name;
                    if (string.IsNullOrWhiteSpace(savedName) ||
                        targetSheetName is not null && !string.Equals(savedName, targetSheetName, StringComparison.Ordinal))
                        throw new InvalidOperationException("Excel did not confirm the copied worksheet name.");

                    return new SheetCopyToFileResult
                    {
                        Success = true,
                        FilePath = batch.WorkbookPath,
                        TargetFile = remote ? normalizedTarget : savedTarget,
                        TargetSheetName = savedName
                    };
                }
                catch (Exception ex)
                {
                    throw new OperationCompletionUnconfirmedException(
                        "Excel reported a successful save, but the copied worksheet or destination could not be confirmed. " +
                        "Inspect the destination workbook before retrying.", ex);
                }
            }
            finally
            {
                ComUtilities.Release(ref copied);
                ComUtilities.Release(ref targetPositionSheet);
                ComUtilities.Release(ref targetSheets);
                ComUtilities.Release(ref sourceSheetObj);
            }
        });
    }

    /// <inheritdoc />
    public OperationResult MoveToFile(string sourceFile, string sourceSheet, string targetFile, string? beforeSheet = null, string? afterSheet = null)
    {
        // Validate positioning parameters
        if (!string.IsNullOrWhiteSpace(beforeSheet) && !string.IsNullOrWhiteSpace(afterSheet))
        {
            throw new ArgumentException("Cannot specify both beforeSheet and afterSheet. Choose one or neither.");
        }

        var (normalizedSource, normalizedTarget) = ValidateCrossFilePaths(sourceFile, targetFile);
        if (string.Equals(normalizedSource, normalizedTarget, StringComparison.OrdinalIgnoreCase))
        {
            throw new ArgumentException("Source and target files must be different. For same-file move, use the 'move' action.");
        }

        // Create a batch with both files open in the same Excel instance
        using var batch = ExcelSession.BeginWorksheetTransfer(normalizedSource, normalizedTarget);
        WorkbookAccessGuard.EnsureWritable(batch, normalizedSource);
        WorkbookAccessGuard.EnsureWritable(batch, normalizedTarget);

        return batch.Execute((ctx, ct) =>
        {
            Excel.Workbook? sourceWb = null;
            Excel.Workbook? targetWb = null;
            Excel.Worksheet? sourceSheetObj = null;
            Excel.Sheets? targetSheets = null;
            object? targetPositionSheet = null;

            try
            {
                // Get both workbooks from the batch
                sourceWb = batch.GetWorkbook(normalizedSource);
                targetWb = batch.GetWorkbook(normalizedTarget);
                EnsureCrossFileTargetFormat(sourceWb, targetWb, normalizedTarget);

                // Find source sheet
                sourceSheetObj = ComUtilities.FindSheet(sourceWb, sourceSheet);
                if (sourceSheetObj == null)
                {
                    throw new InvalidOperationException($"Source sheet '{sourceSheet}' not found in '{Path.GetFileName(sourceFile)}'");
                }

                EnsureStructureEditable(sourceWb, "move a worksheet", "Source workbook");
                EnsureStructureEditable(targetWb, "move a worksheet", "Target workbook");
                if (!string.IsNullOrWhiteSpace(beforeSheet))
                {
                    targetPositionSheet = ComUtilities.FindSheet(targetWb, beforeSheet);
                    if (targetPositionSheet == null)
                    {
                        throw new InvalidOperationException($"Target sheet '{beforeSheet}' not found in '{Path.GetFileName(targetFile)}'");
                    }
                }
                else if (!string.IsNullOrWhiteSpace(afterSheet))
                {
                    targetPositionSheet = ComUtilities.FindSheet(targetWb, afterSheet);
                    if (targetPositionSheet == null)
                    {
                        throw new InvalidOperationException($"Target sheet '{afterSheet}' not found in '{Path.GetFileName(targetFile)}'");
                    }
                }
                else
                {
                    // The final workbook tab can be a chart sheet.
                    targetSheets = targetWb.Sheets;
                    targetPositionSheet = targetSheets[targetSheets.Count];
                }

                Excel.Sheets? sourceWorksheets = null;
                Excel.Sheets? destinationWorksheets = null;
                try
                {
                    sourceWorksheets = sourceWb.Worksheets;
                    destinationWorksheets = targetWb.Worksheets;
                    int sourceCount = sourceWorksheets.Count;
                    int targetCount = destinationWorksheets.Count;
                    ct.ThrowIfCancellationRequested();
                    if (!string.IsNullOrWhiteSpace(beforeSheet))
                        sourceSheetObj.Move(Before: targetPositionSheet);
                    else
                        sourceSheetObj.Move(After: targetPositionSheet);

                    VerifyWorksheetCount(destinationWorksheets, targetCount + 1, "destination");
                    VerifyWorksheetCount(sourceWorksheets, sourceCount - 1, "source");
                }
                finally
                {
                    ComUtilities.Release(ref destinationWorksheets);
                    ComUtilities.Release(ref sourceWorksheets);
                }

                // Persist the destination before saving the deletion in the source.
                var targetSaveCompleted = false;
                try
                {
                    batch.SaveTrackedWorkbook(targetWb, targetFile, ct);
                    targetSaveCompleted = true;
                    batch.SaveTrackedWorkbook(sourceWb, sourceFile, ct);
                }
                catch (InvalidOperationException ex)
                {
                    throw new InvalidOperationException(
                        (targetSaveCompleted
                            ? "Worksheet move: Excel confirmed the target save, but the source save was not confirmed. Both files may contain the worksheet. "
                            : "Worksheet move changed both workbooks in memory, but the target save was not confirmed. The source save was not attempted. ") +
                        "Inspect the reported partial state and any recovery session before retrying. " +
                        "No rollback was performed. " + ex.Message, ex);
                }

                return new OperationResult { Success = true, FilePath = batch.WorkbookPath };
            }
            finally
            {
                ComUtilities.Release(ref targetPositionSheet);
                ComUtilities.Release(ref targetSheets);
                ComUtilities.Release(ref sourceSheetObj);
            }
        });
    }
}
