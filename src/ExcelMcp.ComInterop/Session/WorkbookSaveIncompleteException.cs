namespace Sbroenne.ExcelMcp.ComInterop.Session;

internal sealed class WorkbookSaveIncompleteException(
    string fileName, bool? excelReportedSaveSucceeded, string? observationError,
    bool? hasUnsavedChanges = true, Exception? innerException = null)
    : InvalidOperationException(CreateMessage(fileName, excelReportedSaveSucceeded, hasUnsavedChanges), innerException)
{
    internal bool? ExcelReportedSaveSucceeded { get; } = excelReportedSaveSucceeded;
    internal string? ObservationError { get; } = observationError;
    internal bool? HasUnsavedChanges { get; } = hasUnsavedChanges;

    private static string CreateMessage(string fileName, bool? excelReportedSaveSucceeded, bool? hasUnsavedChanges) =>
        (hasUnsavedChanges == true ? $"Unsaved changes remain in '{fileName}'. " :
            $"The unsaved state of workbook '{fileName}' could not be confirmed after the save attempt. ") +
        (excelReportedSaveSucceeded switch
        {
            true => "Excel reported a successful write during the save call. ",
            false => "Excel reported an unsuccessful save. ",
            _ => "Whether Excel wrote the file is unconfirmed. "
        }) + (hasUnsavedChanges == true
            ? "Compare the workbook with the saved file to see which changes were not saved before retrying."
            : "Inspect the workbook and saved file before retrying.");
}
