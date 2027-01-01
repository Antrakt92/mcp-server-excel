namespace Sbroenne.ExcelMcp.ComInterop.Session;

internal sealed class WorkbookSaveIncompleteException(
    string? fileName, bool? excelReportedSaveSucceeded, string? observationError,
    bool? hasUnsavedChanges = true, Exception? innerException = null, bool pathChanged = false)
    : InvalidOperationException(CreateMessage(fileName, excelReportedSaveSucceeded, hasUnsavedChanges, pathChanged), innerException)
{
    internal bool? ExcelReportedSaveSucceeded { get; } = excelReportedSaveSucceeded;
    internal string? ObservationError { get; } = observationError;
    internal bool? HasUnsavedChanges { get; } = hasUnsavedChanges;

    internal bool PathChanged { get; } = pathChanged;

    private static string CreateMessage(string? fileName, bool? excelReportedSaveSucceeded, bool? hasUnsavedChanges, bool pathChanged)
    {
        // A cancelled or redirected Save As can leave a different file open than the requested target.
        var workbook = fileName is null ? "the open workbook" : $"'{fileName}'";
        var state = hasUnsavedChanges switch
        {
            true => $"Unsaved changes remain in {workbook}. ",
            false => $"Excel reports no pending changes in {workbook}. ",
            null => $"The unsaved state of {workbook} could not be confirmed after the save attempt. "
        };
        var report = excelReportedSaveSucceeded switch
        {
            true => "Excel reported a successful write during the save call. ",
            false => "Excel reported an unsuccessful save. ",
            _ => "Whether Excel wrote the file is unconfirmed. "
        };
        if (pathChanged)
            return "The workbook path changed after saving. " + state + report +
                "Check the original and current locations before continuing.";
        return state + report + (hasUnsavedChanges == true
            ? "Compare the workbook with the saved file to see which changes were not saved before retrying."
            : "Inspect the workbook and saved file before retrying.");
    }
}
