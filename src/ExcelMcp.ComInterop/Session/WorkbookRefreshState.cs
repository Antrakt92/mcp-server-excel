namespace Sbroenne.ExcelMcp.ComInterop.Session;

internal enum WorkbookRefreshState
{
    Ready,
    Refreshing,
    Busy,
    Unknown,
    DialogOpen
}

internal interface IExcelBatchRefreshState
{
    WorkbookRefreshState GetRefreshState();
}

internal sealed class ExcelBusyException(string message, Exception? innerException = null)
    : InvalidOperationException(message, innerException)
{
    internal bool CloseOutcomeUnconfirmed { get; init; }
    // Message is used in automatic shutdown diagnostics. Dialog text is for
    // the explicit response to the workbook user only.
    internal string? ShutdownDialogDetails { get; init; }

    internal const string DialogGuidance =
        "Excel is waiting for input in a dialog. Check the Excel window and ask the user to respond there. " +
        "ExcelMcp does not identify the dialog type, answer, or dismiss it.";

    internal static string GetDialogGuidance(IExcelBatchWindowControl? windowControl) =>
        $"{DialogGuidance} {GetDialogDetails(windowControl)}";

    private static string GetDialogDetails(IExcelBatchWindowControl? windowControl)
    {
        var details = windowControl?.DialogDetails;
        var visibilityError = windowControl?.DialogVisibilityError;
        return (string.IsNullOrWhiteSpace(details) ? "Readable dialog text is unavailable." : details) +
            (visibilityError is null ? "" : $" {visibilityError}");
    }

    internal static void ThrowIfNotReady(
        WorkbookRefreshState state, string operation, IExcelBatchWindowControl? windowControl = null)
    {
        if (state == WorkbookRefreshState.Ready)
        {
            return;
        }

        var reason = state switch
        {
            WorkbookRefreshState.Refreshing => "An Excel data refresh is still running.",
            WorkbookRefreshState.Busy => "Excel is busy. A refresh or another Excel operation may still be running.",
            WorkbookRefreshState.DialogOpen when operation == "shutdown" => DialogGuidance,
            WorkbookRefreshState.DialogOpen => GetDialogGuidance(windowControl),
            _ => "Excel's refresh state could not be confirmed."
        };
        if (state == WorkbookRefreshState.Unknown && operation == "close")
        {
            throw new ExcelBusyException($"Cannot close: {reason} The workbook and save state are unconfirmed.")
            {
                CloseOutcomeUnconfirmed = true
            };
        }
        throw new ExcelBusyException(
            $"Cannot {operation}: {reason} Changes have not been saved or discarded; the workbook remains open. " +
            "Check the session again after the dialog or operation finishes, then retry.")
        {
            ShutdownDialogDetails = state == WorkbookRefreshState.DialogOpen && operation == "shutdown"
                ? GetDialogDetails(windowControl) : null
        };
    }
}
