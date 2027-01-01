using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands.Workbook;

public partial class WorkbookCommands
{
    internal static Action<string>? BeforeNativeSaveAsHookForTests { get; set; }
    internal static Action<string>? BeforeOutputCommitHookForTests { get; set; }
    internal static Action<string>? BeforeCheckedStageOpenForTests { get; set; }
    internal static Action<string>? OpenExportedFileHookForTests { get; set; }

    /// <inheritdoc />
    public OperationResult SaveAs(
        IExcelBatch batch,
        string targetPath,
        WorkbookSaveFormat format = WorkbookSaveFormat.Auto,
        bool overwrite = false)
    {
        var normalizedPath = ValidateOutputPath(targetPath, overwrite);
        var resolvedFormat = ResolveSaveFormat(normalizedPath, format);
        ValidateSaveExtension(normalizedPath, resolvedFormat);

        var owner = batch switch
        {
            ExcelBatch owned => owned,
            AttachedWorkbookBatch attached => attached.Owner,
            _ => null
        };
        if (owner is not null)
            ExcelBusyException.ThrowIfNotReady(owner.GetExecutionPreflightState(), "save-as", batch as IExcelBatchWindowControl);

        return batch.Execute((context, cancellationToken) =>
        {
            var originalFullName = context.Book.FullName;
            using var lease = WorkbookSaveLease.Acquire(normalizedPath, cancellationToken);
            ExcelBusyException.ThrowIfNotReady(
                ExcelDialogProbe.Read(context.ProcessIdentity, batch.Logger), "save-as", batch as IExcelBatchWindowControl);
            ExcelBusyException.ThrowIfNotReady(
                WorkbookRefreshProbe.Read(context.App, context.Book), "save-as");
            var alreadyAtTarget = SaveAsReachedTarget(normalizedPath, batch.WorkbookPath, originalFullName, originalFullName);
            // Renaming the primary would change the recovery path before the destination is safe.
            owner?.EnsureTransferDestinationSaved(context.Book);
            var displayAlerts = context.App.DisplayAlerts;
            var targetAccepted = false;
            (bool? Reported, string? ObservationError) observation;
            Exception? operationFailure = null;
            try
            {
                context.App.DisplayAlerts = false;
                observation = ExcelShutdownService.SaveAndObserve(context.Book,
                    () => context.Book.SaveAs(
                        normalizedPath,
                        ToExcelFileFormat(resolvedFormat),
                        Type.Missing,
                        Type.Missing,
                        false,
                        false,
                        Excel.XlSaveAsAccessMode.xlNoChange,
                        Excel.XlSaveConflictResolution.xlLocalSessionChanges,
                        false,
                        Type.Missing,
                        Type.Missing,
                        Type.Missing),
                    fileName: null, batch.Logger, beforeSave: () =>
                    {
                        BeforeNativeSaveAsHookForTests?.Invoke(normalizedPath);
                        WorkbookSaveLease.VerifyWorkbook(context.Book, originalFullName);
                        ThrowIfOutputFileExists(normalizedPath, overwrite);
                        owner?.MarkSavePending(context.Book);
                    });
            }
            catch (Exception ex)
            {
                operationFailure = ex;
                throw;
            }
            finally
            {
                CompleteSaveAs(
                    () => context.App.DisplayAlerts = displayAlerts,
                    () =>
                    {
                        var reported = context.Book.FullName;
                        targetAccepted = SaveAsReachedTarget(normalizedPath, batch.WorkbookPath, originalFullName, reported);
                        if (targetAccepted)
                        {
                            batch.UpdateWorkbookPath(normalizedPath);
                            var synced = batch switch
                            {
                                ExcelBatch owned => owned.SyncedLocations,
                                AttachedWorkbookBatch attached => attached.SyncedLocations,
                                _ => null
                            };
                            synced?.Record(normalizedPath, reported);
                        }
                    },
                    operationFailure);
            }

            // BeforeSave can veto Save As without throwing or making a clean workbook dirty.
            // If the path did not change, Saved and FullName alone cannot confirm the write.
            if (targetAccepted && (observation.Reported == false || observation.Reported is null && alreadyAtTarget))
            {
                var cause = observation.ObservationError is { } error ? new InvalidOperationException(error) : null;
                throw new OperationCompletionUnconfirmedException(
                    "Excel did not confirm writing the Save As target. Check the open workbook and saved file before retrying.", cause);
            }
            if (!targetAccepted)
            {
                throw new OperationCompletionUnconfirmedException(
                    "Excel did not confirm the requested Save As location. " +
                    "The workbook remains open. Use CLI 'session discover' or MCP 'file_read' action 'discover' " +
                    "to verify its current location and saved state before retrying.");
            }

            owner?.ConfirmSave(context.Book);
            return new OperationResult
            {
                Success = true,
                Action = "save-as",
                FilePath = normalizedPath,
                Message = $"Workbook saved as '{normalizedPath}'"
            };
        });
    }

    internal static void CompleteSaveAs(Action restoreAlerts, Action reconcilePath, Exception? operationFailure)
    {
        try
        {
            var pendingFailure = operationFailure;
            try
            {
                OperationCleanup.Run(restoreAlerts, operationFailure);
            }
            catch (Exception exception)
            {
                pendingFailure = exception;
                throw;
            }
            finally
            {
                OperationCleanup.Run(reconcilePath, pendingFailure);
            }
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            throw new OperationCompletionUnconfirmedException(
                "Could not finish Save As verification. Check Excel's alerts, the open workbook location and the saved file before retrying.", ex);
        }
    }

    internal static bool SaveAsReachedTarget(
        string targetPath, string trackedPath, string originalFullName, string actualFullName)
    {
        var locationConfirmed = string.Equals(trackedPath, targetPath, StringComparison.OrdinalIgnoreCase)
            || !string.Equals(actualFullName, originalFullName, StringComparison.OrdinalIgnoreCase);
        if (WorkbookLocation.IsRemote(actualFullName))
        {
            // OneDrive can report a SharePoint URL for an Excel-owned local target.
            var remoteName = Path.GetFileName(Uri.UnescapeDataString(new Uri(actualFullName).AbsolutePath));
            return string.Equals(remoteName, Path.GetFileName(targetPath), StringComparison.OrdinalIgnoreCase)
                && locationConfirmed;
        }

        return Path.IsPathFullyQualified(actualFullName)
            && (string.Equals(actualFullName, targetPath, StringComparison.OrdinalIgnoreCase)
                || locationConfirmed && WorkbookLocation.MatchesReportedLocation(targetPath, actualFullName));
    }

    /// <inheritdoc />
    public WorkbookSaveCopyResult SaveCopyAs(
        IExcelBatch batch, string targetPath, bool overwrite = false, WorkbookCopyPackageCheck? packageCheck = null)
    {
        var normalizedPath = ValidateOutputPath(
            packageCheck is null ? targetPath : WorkbookPackageComparison.NormalizePackagePath(targetPath), overwrite);
        var outputExtension = Path.GetExtension(normalizedPath);
        string? baselinePath = null;
        string[]? allowedParts = null;
        if (packageCheck is not null)
        {
            baselinePath = WorkbookPackageComparison.NormalizePackagePath(packageCheck.BaselinePath);
            if (!outputExtension.Equals(Path.GetExtension(baselinePath), StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("A checked copy and its baseline must have the same .xlsx or .xlsm extension.", nameof(packageCheck));
            if (packageCheck.AllowedParts is null)
                throw new ArgumentException("Supply allowedParts explicitly. Use [] to require no package changes.", nameof(packageCheck));

            allowedParts = WorkbookPackageComparison.ValidateAllowlist(packageCheck.AllowedParts).ToArray();
            ValidateCheckedCopyDestination(baselinePath, normalizedPath, batch.WorkbookPath);
        }

        var writePath = CreateOutputStagingPath(normalizedPath);
        return batch.Execute((context, cancellationToken) =>
        {
            var originalFullName = context.Book.FullName;
            // Wait before opening the baseline. Its read-only sharing can block another writer.
            using var lease = WorkbookSaveLease.Acquire(writePath, cancellationToken);
            // An interactive or VBA Save As can change the format before discovery updates the session path.
            var currentExtension = context.Book.FileFormat switch
            {
                Excel.XlFileFormat.xlOpenXMLWorkbook or Excel.XlFileFormat.xlOpenXMLStrictWorkbook => ".xlsx",
                Excel.XlFileFormat.xlOpenXMLWorkbookMacroEnabled => ".xlsm",
                Excel.XlFileFormat.xlExcel12 => ".xlsb",
                Excel.XlFileFormat.xlExcel8 or Excel.XlFileFormat.xlWorkbookNormal => ".xls",
                _ when !string.IsNullOrEmpty(context.Book.Path) => WorkbookLocation.GetExtension(context.Book.FullName),
                var format => throw new InvalidOperationException(
                    $"Save Copy As cannot determine an output extension for never-saved workbook format '{format}'.")
            };
            if (!string.Equals(currentExtension, outputExtension, StringComparison.OrdinalIgnoreCase))
            {
                throw new ArgumentException(
                    $"Save Copy As preserves the current workbook format. Output extension must be '{currentExtension}'.",
                    nameof(targetPath));
            }

            if (baselinePath is not null)
                ValidateCheckedCopyDestination(baselinePath, normalizedPath, context.Book.FullName);

            // Keep the baseline stable across Excel's native save, comparison, and output commit.
            using var baseline = baselinePath is null ? null :
                new FileStream(baselinePath, FileMode.Open, FileAccess.Read, FileShare.Read);
            if (baseline is not null)
                cancellationToken.ThrowIfCancellationRequested();

            FileStream? staged = null;
            bool published = false;
            bool checkedStageNeedsHandle = false;
            Exception? operationFailure = null;
            try
            {
                WorkbookSaveLease.VerifyWorkbook(context.Book, originalFullName);
                context.Book.SaveCopyAs(writePath);
                // Only the native write needs the folder. Keep the baseline pinned through publication.
                lease?.Dispose();
                WorkbookPackageComparisonResult? comparison = null;
                if (baseline is null)
                {
                    BeforeOutputCommitHookForTests?.Invoke(writePath);
                    PublishStagedOutput(writePath, normalizedPath, overwrite);
                }
                else
                {
                    // Verify and publish through the same Windows file handle.
                    checkedStageNeedsHandle = true;
                    BeforeCheckedStageOpenForTests?.Invoke(writePath);
                    staged = CheckedWorkbookCopyFile.Open(writePath);
                    BeforeOutputCommitHookForTests?.Invoke(writePath);
                    comparison = WorkbookPackageComparison.Compare(
                        baseline, staged, baselinePath!, writePath, allowedParts, cancellationToken);
                    if (!comparison.MatchesAllowlist)
                        return new WorkbookSaveCopyResult
                        {
                            Action = "save-copy-as",
                            FilePublished = false,
                            PackageComparison = comparison,
                            ErrorCategory = "Conflict",
                            ErrorMessage = "Excel changed package parts outside the allowlist. The staged copy was discarded."
                        };

                    ValidateCheckedCopyDestination(baselinePath!, normalizedPath, context.WorkbookPath, context.Book.FullName);
                    cancellationToken.ThrowIfCancellationRequested();
                    CheckedWorkbookCopyFile.Publish(staged, normalizedPath, overwrite);
                }

                published = true;
                return new WorkbookSaveCopyResult
                {
                    Success = true,
                    Action = "save-copy-as",
                    FilePath = normalizedPath,
                    FilePublished = comparison is null ? null : true,
                    PackageComparison = comparison,
                    Message = $"Workbook copy saved to '{normalizedPath}'"
                };
            }
            catch (Exception ex)
            {
                operationFailure = ex;
                throw;
            }
            finally
            {
                if (staged is not null)
                {
                    using (staged)
                    {
                        if (!published)
                            OperationCleanup.Run(() => CheckedWorkbookCopyFile.MarkForDeletion(staged, writePath), operationFailure);
                    }
                }
                else if (!checkedStageNeedsHandle)
                {
                    OperationCleanup.Run(() => File.Delete(writePath), operationFailure);
                }
            }
        });
    }

    private static void ValidateCheckedCopyDestination(
        string baselinePath, string destinationPath, string workbookPath, string? reportedPath = null)
    {
        if (WorkbookLocation.MatchesReportedLocation(baselinePath, destinationPath))
            throw new ArgumentException("The checked copy destination must not refer to the baseline workbook.", nameof(destinationPath));
        // Keep the tracked local path protected even when Excel reports a cloud URL.
        if (MatchesWorkbook(workbookPath) || reportedPath is not null &&
            !string.Equals(reportedPath, workbookPath, StringComparison.OrdinalIgnoreCase) && MatchesWorkbook(reportedPath))
            throw new ArgumentException("The checked copy destination must not refer to the active workbook.", nameof(destinationPath));

        bool MatchesWorkbook(string path) => !WorkbookLocation.IsRemote(path) && Path.IsPathFullyQualified(path) &&
            WorkbookLocation.MatchesReportedLocation(path, destinationPath);
    }

    /// <inheritdoc />
    public OperationResult ExportFixedFormat(
        IExcelBatch batch,
        string targetPath,
        FixedFormatType formatType = FixedFormatType.Pdf,
        FixedFormatQuality quality = FixedFormatQuality.Standard,
        bool includeDocumentProperties = true,
        bool ignorePrintAreas = false,
        int? fromPage = null,
        int? toPage = null,
        bool openAfterPublish = false,
        bool overwrite = false)
    {
        ValidatePageRange(fromPage, toPage);
        var normalizedPath = ValidateOutputPath(targetPath, overwrite);
        var expectedExtension = formatType == FixedFormatType.Pdf ? ".pdf" : ".xps";
        if (!string.Equals(Path.GetExtension(normalizedPath), expectedExtension, StringComparison.OrdinalIgnoreCase))
        {
            throw new ArgumentException(
                $"{formatType} export requires the '{expectedExtension}' file extension.",
                nameof(targetPath));
        }

        var writePath = CreateOutputStagingPath(normalizedPath);
        return batch.Execute((context, _) =>
        {
            Exception? operationFailure = null;
            try
            {
                context.Book.ExportAsFixedFormat(
                    formatType == FixedFormatType.Pdf
                        ? Excel.XlFixedFormatType.xlTypePDF
                        : Excel.XlFixedFormatType.xlTypeXPS,
                    writePath,
                    quality == FixedFormatQuality.Standard
                        ? Excel.XlFixedFormatQuality.xlQualityStandard
                        : Excel.XlFixedFormatQuality.xlQualityMinimum,
                    includeDocumentProperties,
                    ignorePrintAreas,
                    fromPage ?? Type.Missing,
                    toPage ?? Type.Missing,
                    OpenAfterPublish: false,
                    Type.Missing);

                BeforeOutputCommitHookForTests?.Invoke(writePath);
                PublishStagedOutput(writePath, normalizedPath, overwrite);
                OperationWarning? warning = null;
                if (openAfterPublish)
                {
                    try
                    {
                        if (OpenExportedFileHookForTests is { } openFile)
                            openFile(normalizedPath);
                        else
                        {
                            using var process = System.Diagnostics.Process.Start(
                                new System.Diagnostics.ProcessStartInfo(normalizedPath) { UseShellExecute = true });
                        }
                    }
                    catch (System.ComponentModel.Win32Exception ex)
                    {
                        warning = new OperationWarning(
                            "ViewerLaunchFailed", $"The exported file could not be opened in its viewer: {ex.Message}", normalizedPath);
                    }
                }

                return new OperationResult
                {
                    Success = true,
                    Action = "export-fixed-format",
                    FilePath = normalizedPath,
                    Message = $"Workbook exported to '{normalizedPath}'",
                    Warning = warning
                };
            }
            catch (Exception ex)
            {
                operationFailure = ex;
                throw;
            }
            finally
            {
                OperationCleanup.Run(() => File.Delete(writePath), operationFailure);
            }
        });
    }

    internal static string ValidateOutputPath(string outputPath, bool overwrite)
    {
        if (string.IsNullOrWhiteSpace(outputPath))
        {
            throw new ArgumentException("Output path cannot be empty.", nameof(outputPath));
        }

        var normalizedPath = FilePathValidation.NormalizeAbsoluteWindowsPath(outputPath);
        var directory = Path.GetDirectoryName(normalizedPath);
        if (string.IsNullOrEmpty(directory) || !Directory.Exists(directory))
        {
            throw new DirectoryNotFoundException($"Output directory does not exist: '{directory}'.");
        }

        ThrowIfOutputFileExists(normalizedPath, overwrite);
        return normalizedPath;
    }

    private static void ThrowIfOutputFileExists(string normalizedPath, bool overwrite)
    {
        if (!overwrite && File.Exists(normalizedPath))
        {
            throw new IOException($"Output file already exists: '{normalizedPath}'.");
        }
    }

    internal static string CreateOutputStagingPath(string normalizedPath)
    {
        var directory = Path.GetDirectoryName(normalizedPath)!;
        var extension = Path.GetExtension(normalizedPath);
        return Path.Combine(directory, $".excelmcp.{Guid.NewGuid():N}.tmp{extension}");
    }

    internal static void PublishStagedOutput(string writePath, string normalizedPath, bool overwrite)
    {
        const int errorFileExists = unchecked((int)0x80070050);
        const int errorAlreadyExists = unchecked((int)0x800700B7);
        try
        {
            File.Move(writePath, normalizedPath, overwrite);
        }
        catch (IOException exception) when (!overwrite && exception.HResult is errorFileExists or errorAlreadyExists)
        {
            throw new IOException($"Output file already exists: '{normalizedPath}'.", exception);
        }
    }

    private static WorkbookSaveFormat ResolveSaveFormat(string outputPath, WorkbookSaveFormat format)
    {
        if (format != WorkbookSaveFormat.Auto)
        {
            return format;
        }

        return Path.GetExtension(outputPath).ToLowerInvariant() switch
        {
            ".xlsx" => WorkbookSaveFormat.Xlsx,
            ".xlsm" => WorkbookSaveFormat.Xlsm,
            ".xlsb" => WorkbookSaveFormat.Xlsb,
            ".xls" => WorkbookSaveFormat.Xls,
            var extension => throw new ArgumentException(
                $"Cannot infer workbook format from extension '{extension}'. Supported extensions: .xlsx, .xlsm, .xlsb, .xls.")
        };
    }

    private static void ValidateSaveExtension(string outputPath, WorkbookSaveFormat format)
    {
        var expectedExtension = format switch
        {
            WorkbookSaveFormat.Xlsx => ".xlsx",
            WorkbookSaveFormat.Xlsm => ".xlsm",
            WorkbookSaveFormat.Xlsb => ".xlsb",
            WorkbookSaveFormat.Xls => ".xls",
            _ => throw new ArgumentOutOfRangeException(nameof(format), format, "Unsupported Save As format.")
        };

        if (!string.Equals(Path.GetExtension(outputPath), expectedExtension, StringComparison.OrdinalIgnoreCase))
        {
            throw new ArgumentException(
                $"Save As format '{format}' requires the '{expectedExtension}' file extension.",
                nameof(outputPath));
        }
    }

    private static Excel.XlFileFormat ToExcelFileFormat(WorkbookSaveFormat format)
    {
        return format switch
        {
            WorkbookSaveFormat.Xlsx => Excel.XlFileFormat.xlOpenXMLWorkbook,
            WorkbookSaveFormat.Xlsm => Excel.XlFileFormat.xlOpenXMLWorkbookMacroEnabled,
            WorkbookSaveFormat.Xlsb => Excel.XlFileFormat.xlExcel12,
            WorkbookSaveFormat.Xls => Excel.XlFileFormat.xlExcel8,
            _ => throw new ArgumentOutOfRangeException(nameof(format), format, "Unsupported Save As format.")
        };
    }

    private static void ValidatePageRange(int? fromPage, int? toPage)
    {
        if (fromPage is <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(fromPage), "fromPage must be greater than zero.");
        }

        if (toPage is <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(toPage), "toPage must be greater than zero.");
        }

        if (fromPage.HasValue && toPage.HasValue && fromPage > toPage)
        {
            throw new ArgumentException("fromPage cannot be greater than toPage.");
        }
    }
}
