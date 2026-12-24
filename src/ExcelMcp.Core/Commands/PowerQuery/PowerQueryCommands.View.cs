using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands;

public partial class PowerQueryCommands
{
    /// <inheritdoc />
    public PowerQueryViewResult View(IExcelBatch batch, string queryName)
    {
        var result = new PowerQueryViewResult
        {
            FilePath = batch.WorkbookPath,
            QueryName = queryName
        };

        ValidateQueryName(queryName);

        return batch.Execute((ctx, ct) =>
        {
            Excel.WorkbookQuery? query = null;

            try
            {
                query = RequireQuery(ctx.Book, queryName);

                string mCode = query.Formula?.ToString() ?? "";
                result.MCode = mCode;
                result.CharacterCount = mCode.Length;

                var loadState = DetectLoadState(ctx.Book, queryName, ct);
                result.LoadMode = loadState.LoadMode;
                result.TargetSheet = loadState.TargetSheet;
                result.HasConnection = loadState.HasConnection;
                result.IsLoadedToDataModel = loadState.IsLoadedToDataModel;
                result.IsConnectionOnly = loadState.IsConnectionOnly;

                result.Success = true;
                return result;
            }
            finally
            {
                ComUtilities.Release(ref query);
            }
        });
    }
}
