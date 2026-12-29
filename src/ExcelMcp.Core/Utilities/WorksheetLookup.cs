using Sbroenne.ExcelMcp.ComInterop;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Utilities;

internal static class WorksheetLookup
{
    internal static Excel.Worksheet Require(Excel.Workbook workbook, string sheetName) =>
        ComUtilities.FindSheet(workbook, sheetName)
        ?? throw new InvalidOperationException($"Sheet '{sheetName}' not found.");

    internal static Excel.Worksheet Get(Excel.Workbook workbook, string? name)
    {
        if (string.IsNullOrEmpty(name))
            return (Excel.Worksheet)workbook.ActiveSheet;

        Excel.Sheets? sheets = null;
        try
        {
            sheets = workbook.Worksheets;
            return (Excel.Worksheet)sheets[name];
        }
        finally
        {
            ComUtilities.Release(ref sheets);
        }
    }
}
