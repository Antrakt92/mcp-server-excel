using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Formatting;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands;

/// <summary>
/// Power Query Create operation
/// </summary>
public partial class PowerQueryCommands
{
    /// <summary>
    /// Creates new Power Query from M code with specified load destination.
    /// M code is preserved exactly by default. Remote formatting is only used when explicitly requested.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="queryName">Name for the new query</param>
    /// <param name="mCode">Power Query M code</param>
    /// <param name="loadMode">Where to load the data (default: LoadToTable)</param>
    /// <param name="targetSheet">Target worksheet name (defaults to queryName if not specified)</param>
    /// <param name="targetCellAddress">Target cell address (e.g., "A1", "B5")</param>
    /// <exception cref="ArgumentException">Thrown when inputs are invalid</exception>
    /// <exception cref="InvalidOperationException">Thrown when query already exists or creation fails</exception>
    public PowerQueryCreateResult Create(
        IExcelBatch batch,
        string queryName,
        string mCode,
        PowerQueryLoadMode loadMode = PowerQueryLoadMode.LoadToTable,
        string? targetSheet = null,
        string? targetCellAddress = null,
        bool formatMCode = false)
    {
        // Validate inputs
        if (string.IsNullOrWhiteSpace(queryName))
        {
            throw new ArgumentException("Query name cannot be empty", nameof(queryName));
        }

        if (string.IsNullOrWhiteSpace(mCode))
        {
            throw new ArgumentException("M code cannot be empty", nameof(mCode));
        }

        string mCodeToSave = formatMCode
            ? MCodeFormatter.FormatAsync(mCode).GetAwaiter().GetResult()
            : mCode;

        targetSheet = ResolveLoadWorksheetName(loadMode, queryName, targetSheet);
        targetCellAddress ??= "A1";

        var started = System.Diagnostics.Stopwatch.GetTimestamp();
        return ExcelBatchWait.Execute(batch, ComInteropConstants.DataOperationTimeout, (ctx, ct) =>
        {
            Excel.Queries? queries = null;
            Excel.WorkbookQuery? query = null;
            bool queryCreated = false;

            try
            {
                queries = ctx.Book.Queries;

                // Check if query already exists
                Excel.WorkbookQuery? existingQuery = FindQueryByName(queries, queryName);
                if (existingQuery != null)
                {
                    ComUtilities.Release(ref existingQuery);
                    throw new InvalidOperationException($"Query '{queryName}' already exists");
                }

                if (targetSheet is not null)
                    PreflightWorksheetLoad(ctx.Book, targetSheet, targetCellAddress, ct);

                // Step 1: Create the query (always creates in ConnectionOnly mode initially)
                query = queries.Add(queryName, mCodeToSave);
                queryCreated = true;

                // Step 2: Apply load destination based on mode
                var result = new PowerQueryCreateResult
                {
                    FilePath = batch.WorkbookPath,
                    QueryName = queryName,
                    LoadDestination = loadMode,
                    WorksheetName = targetSheet,
                    TargetCellAddress = targetSheet is null ? null : targetCellAddress,
                    QueryCreated = true
                };

                ApplyLoadDestination(ctx.Book, result, loadMode, targetSheet, targetCellAddress, ct);
                result.DataLoaded = loadMode != PowerQueryLoadMode.ConnectionOnly;
                result.DurationMs = System.Diagnostics.Stopwatch.GetElapsedTime(started).TotalMilliseconds;
                return result;
            }
            catch (Exception ex) when (queryCreated && !ct.IsCancellationRequested && CanReportMutationFailure(ex))
            {
                throw CreateMutationFailure(ex, queryName, queryCreated: true,
                    state => InspectMutationState(ctx.Book, state, ct));
            }
            finally
            {
                ComUtilities.Release(ref query);
                ComUtilities.Release(ref queries);
            }
        });
    }

    /// <summary>
    /// Finds a query by name in the queries collection.
    /// Returns null if not found.
    /// </summary>
    private static Excel.WorkbookQuery? FindQueryByName(Excel.Queries queriesCollection, string queryName)
    {
        int count = queriesCollection.Count;
        for (int i = 1; i <= count; i++)
        {
            Excel.WorkbookQuery? query = null;
            try
            {
                query = queriesCollection.Item(i);
                string name = query.Name ?? string.Empty;

                if (name.Equals(queryName, StringComparison.OrdinalIgnoreCase))
                {
                    var result = query;
                    query = null;
                    return result; // Caller must release
                }
            }
            finally
            {
                if (query != null)
                {
                    ComUtilities.Release(ref query);
                }
            }
        }

        return null;
    }
}
