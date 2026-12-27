using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;

namespace Sbroenne.ExcelMcp.Core.Commands;

/// <summary>
/// Data Model DMV (Dynamic Management View) query execution
/// </summary>
public partial class DataModelCommands
{
    /// <inheritdoc />
    public DmvQueryResult ExecuteDmv(IExcelBatch batch, string dmvQuery)
    {
        // Validate input
        if (string.IsNullOrWhiteSpace(dmvQuery))
        {
            throw new ArgumentException("dmvQuery is required for execute-dmv action", nameof(dmvQuery));
        }

        var result = new DmvQueryResult
        {
            FilePath = batch.WorkbookPath,
            DmvQuery = dmvQuery
        };

        ReadModelQuery(batch, dmvQuery, result.Columns, result.Rows, isDax: false);
        result.ColumnCount = result.Columns.Count;
        result.RowCount = result.Rows.Count;
        result.Success = true;
        return result;
    }
}
