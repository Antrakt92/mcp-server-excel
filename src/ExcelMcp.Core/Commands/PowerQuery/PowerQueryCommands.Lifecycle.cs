using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands;

public partial class PowerQueryCommands
{
    /// <inheritdoc />
    public PowerQueryListResult List(IExcelBatch batch)
    {
        var result = new PowerQueryListResult { FilePath = batch.WorkbookPath };

        return batch.Execute((ctx, ct) =>
        {
            Excel.Queries? queriesCollection = null;
            try
            {
                queriesCollection = ctx.Book.Queries;
                int count = queriesCollection.Count;

                for (int i = 1; i <= count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    Excel.WorkbookQuery? query = null;
                    try
                    {
                        query = queriesCollection.Item(i);
                        string name = query.Name ??
                            throw new InvalidOperationException(
                                $"Power Query at index {i} did not expose a name.");
                        string formula = query.Formula?.ToString() ?? string.Empty;
                        string preview = formula.Length > 80 ? formula[..77] + "..." : formula;
                        result.Queries.Add(new PowerQueryInfo
                        {
                            Name = name,
                            FormulaPreview = preview,
                            CharacterCount = formula.Length
                        });
                    }
                    finally
                    {
                        ComUtilities.Release(ref query);
                    }
                }

                if (result.Queries.Count > 0)
                {
                    var names = result.Queries.Select(query => query.Name);
                    var sheets = FindLoadedSheets(ctx.Book, new HashSet<string>(names, StringComparer.OrdinalIgnoreCase), ct);
                    var modelQueries = FindModelQueries(ctx.Book, new HashSet<string>(names, StringComparer.OrdinalIgnoreCase), ct);
                    foreach (var query in result.Queries)
                    {
                        ct.ThrowIfCancellationRequested();
                        var loadState = GetLoadState(sheets.GetValueOrDefault(query.Name), modelQueries.Contains(query.Name));
                        query.LoadMode = loadState.LoadMode;
                        query.TargetSheet = loadState.TargetSheet;
                        query.IsConnectionOnly = loadState.IsConnectionOnly;
                        query.IsLoadedToDataModel = loadState.IsLoadedToDataModel;
                    }
                }

                result.Success = true;
                return result;
            }
            finally
            {
                ComUtilities.Release(ref queriesCollection);
            }
        });
    }

    /// <inheritdoc />
    public PowerQueryLoadConfigResult GetLoadConfig(IExcelBatch batch, string queryName)
    {
        var result = new PowerQueryLoadConfigResult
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

                var loadState = DetectLoadState(ctx.Book, queryName, ct);
                result.HasConnection = loadState.HasConnection;
                result.LoadMode = loadState.LoadMode;
                result.TargetSheet = loadState.TargetSheet;
                result.IsLoadedToDataModel = loadState.IsLoadedToDataModel;
                result.Success = true;
                return result;
            }
            finally
            {
                ComUtilities.Release(ref query);
            }
        });
    }

    /// <inheritdoc />
    public OperationResult Delete(IExcelBatch batch, string queryName)
    {
        ValidateQueryName(queryName);

        return batch.Execute((ctx, ct) =>
        {
            Excel.WorkbookQuery? query = null;

            try
            {
                query = RequireQuery(ctx.Book, queryName);

                UnloadFromDestinations(ctx.Book, queryName);
                query.Delete();

                return new OperationResult { Success = true, FilePath = batch.WorkbookPath };
            }
            finally
            {
                ComUtilities.Release(ref query);
            }
        });
    }

    /// <inheritdoc />
    public OperationResult Unload(IExcelBatch batch, string queryName)
    {
        var result = new OperationResult
        {
            FilePath = batch.WorkbookPath,
            Action = "unload"
        };

        ValidateQueryName(queryName);

        return batch.Execute((ctx, ct) =>
        {
            Excel.WorkbookQuery? query = null;

            try
            {
                query = RequireQuery(ctx.Book, queryName);

                UnloadFromDestinations(ctx.Book, queryName);

                result.Success = true;
                return result;
            }
            finally
            {
                ComUtilities.Release(ref query);
            }
        }, cancellationToken: default);
    }

    // Remove only the query's tables and connections. Delete also removes the definition.
    private static void UnloadFromDestinations(Excel.Workbook workbook, string queryName)
    {
        Excel.Sheets? worksheets = null;

        try
        {
            worksheets = workbook.Worksheets;
            int worksheetCount = worksheets.Count;

            for (int i = 1; i <= worksheetCount; i++)
            {
                Excel.Worksheet? sheet = null;
                Excel.ListObjects? listObjects = null;

                try
                {
                    sheet = (Excel.Worksheet)worksheets[i];
                    listObjects = sheet.ListObjects;
                    int tableCount = listObjects.Count;

                    // Iterate backwards to safely delete while iterating
                    for (int j = tableCount; j >= 1; j--)
                    {
                        Excel.ListObject? table = null;
                        Excel.QueryTable? queryTable = null;
                        Excel.WorkbookConnection? workbookConnection = null;
                        Excel.OLEDBConnection? oleDbConnection = null;

                        try
                        {
                            table = listObjects[j];
                            if (table.SourceType is not (Excel.XlListObjectSourceType.xlSrcExternal or Excel.XlListObjectSourceType.xlSrcQuery))
                                continue;

                            queryTable = table.QueryTable;
                            if (queryTable is null)
                                continue;

                            workbookConnection = queryTable.WorkbookConnection;
                            if (workbookConnection?.Type != Excel.XlConnectionType.xlConnectionTypeOLEDB)
                                continue;

                            oleDbConnection = workbookConnection.OLEDBConnection;
                            if (oleDbConnection is null)
                                continue;

                            object? connectionValue = oleDbConnection.Connection;
                            if (PowerQuery.PowerQueryHelpers.MatchesMashupLocation(
                                connectionValue?.ToString(), queryName))
                            {
                                table.Delete();
                            }
                        }
                        finally
                        {
                            ComUtilities.Release(ref oleDbConnection);
                            ComUtilities.Release(ref workbookConnection);
                            ComUtilities.Release(ref queryTable);
                            ComUtilities.Release(ref table);
                        }
                    }
                }
                finally
                {
                    ComUtilities.Release(ref listObjects);
                    ComUtilities.Release(ref sheet);
                }
            }

            PowerQuery.PowerQueryHelpers.RemoveConnectionsByMashupLocation(
                workbook,
                queryName);
        }
        finally
        {
            ComUtilities.Release(ref worksheets);
        }
    }
}
