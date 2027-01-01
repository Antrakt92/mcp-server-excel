using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.Core.Models;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands;

public partial class PowerQueryCommands
{
    private static void ReadLoadMetrics(
        Excel.Workbook workbook, string queryName, PowerQueryOperationResult result, CancellationToken ct)
    {
        VisitWorksheetLoads(workbook, ct, location => queryName.Equals(location, StringComparison.OrdinalIgnoreCase),
            (_, table, _) =>
        {
            Excel.ListRows? rows = null;
            try
            {
                rows = table.ListRows;
                result.WorksheetRowsLoaded = (result.WorksheetRowsLoaded ?? 0) + rows.Count;
            }
            finally
            {
                ComUtilities.Release(ref rows);
            }
        });

        Excel.Model? model = null;
        Excel.ModelTables? modelTables = null;
        try
        {
            model = workbook.Model;
            modelTables = model.ModelTables;
            for (int i = 1; i <= modelTables.Count; i++)
            {
                ct.ThrowIfCancellationRequested();
                Excel.ModelTable? table = null;
                Excel.WorkbookConnection? connection = null;
                try
                {
                    table = modelTables.Item(i);
                    connection = table.SourceWorkbookConnection;
                    if (connection != null && MatchesDataModelSourceConnection(connection, queryName))
                        result.ModelRowsLoaded = (result.ModelRowsLoaded ?? 0) + table.RecordCount;
                }
                finally
                {
                    ComUtilities.Release(ref connection);
                    ComUtilities.Release(ref table);
                }
            }
        }
        finally
        {
            ComUtilities.Release(ref modelTables);
            ComUtilities.Release(ref model);
        }

        result.RowsLoaded = (result.WorksheetRowsLoaded, result.ModelRowsLoaded) switch
        {
            ({ } worksheet, { } dataModel) => worksheet == dataModel ? worksheet : null,
            ({ } worksheet, null) => worksheet,
            (null, { } dataModel) => dataModel,
            _ => null
        };
    }
}
