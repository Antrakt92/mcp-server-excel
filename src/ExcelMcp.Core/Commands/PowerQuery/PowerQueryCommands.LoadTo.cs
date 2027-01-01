using System.Globalization;
using System.Runtime.InteropServices;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands;

public partial class PowerQueryCommands
{
    /// <inheritdoc />
    public PowerQueryLoadResult LoadTo(
        IExcelBatch batch,
        string queryName,
        PowerQueryLoadMode loadMode,
        string? targetSheet = null,
        string? targetCellAddress = null)
    {
        targetSheet = ResolveLoadWorksheetName(loadMode, queryName, targetSheet);
        if (!string.IsNullOrWhiteSpace(targetCellAddress) && targetSheet is null)
        {
            throw new ArgumentException("targetCellAddress is only supported when loadMode is 'LoadToTable' or 'LoadToBoth'.", nameof(targetCellAddress));
        }

        targetCellAddress ??= "A1"; // Default cell address

        var timeout = ComInteropConstants.DataOperationTimeout;

        var started = System.Diagnostics.Stopwatch.GetTimestamp();
        return ExcelBatchWait.Execute(batch, timeout, (ctx, ct) =>
        {
            Excel.WorkbookQuery? query = null;
            bool destinationsChanging = false;
            var result = new PowerQueryLoadResult
            {
                FilePath = batch.WorkbookPath,
                QueryName = queryName,
                LoadDestination = loadMode,
                WorksheetName = targetSheet,
                TargetCellAddress = targetSheet is null ? null : targetCellAddress
            };

            try
            {
                query = RequireQuery(ctx.Book, queryName);

                if (targetSheet is not null)
                    PreflightWorksheetLoad(ctx.Book, targetSheet, targetCellAddress, ct, replacingQueryName: queryName);

                // Always clean up current destinations before applying the new load mode.
                // This ensures clean state transitions in all directions:
                // LoadToTable → DataModel (removes old ListObject + worksheet connection)
                // DataModel → LoadToTable (removes old Data Model connection)
                // LoadToBoth → ConnectionOnly (removes both destinations)
                // etc.
                destinationsChanging = true;
                UnloadFromDestinations(ctx.Book, queryName);

                ApplyLoadDestination(ctx.Book, result, loadMode, targetSheet, targetCellAddress, ct);
                result.ConfigurationApplied = true;
                result.DataRefreshed = loadMode != PowerQueryLoadMode.ConnectionOnly;
                result.DurationMs = System.Diagnostics.Stopwatch.GetElapsedTime(started).TotalMilliseconds;
                return result;
            }
            catch (Exception ex) when (destinationsChanging && !ct.IsCancellationRequested && CanReportMutationFailure(ex))
            {
                throw CreateMutationFailure(ex, queryName, queryCreated: false,
                    state => InspectMutationState(ctx.Book, state, ct), loadDestinationChanged: true);
            }
            finally
            {
                ComUtilities.Release(ref query);
            }
        });
    }

    private static string? ResolveLoadWorksheetName(PowerQueryLoadMode loadMode, string queryName, string? targetSheet)
    {
        if (!Enum.IsDefined(loadMode))
            throw new ArgumentOutOfRangeException(nameof(loadMode));
        if (loadMode is not (PowerQueryLoadMode.LoadToTable or PowerQueryLoadMode.LoadToBoth))
            return null;
        return string.IsNullOrWhiteSpace(targetSheet) ? queryName : targetSheet;
    }

    private static void PreflightWorksheetLoad(Excel.Workbook workbook, string sheetName,
        string targetCellAddress, CancellationToken cancellationToken, string? replacingQueryName = null)
    {
        Excel.Sheets? worksheets = null;
        Excel.Worksheet? sheet = null;
        Excel.Range? destination = null;
        try
        {
            worksheets = workbook.Worksheets;
            sheet = FindLoadWorksheet(worksheets, sheetName, cancellationToken);
            if (sheet is null)
            {
                // Excel adds a sheet before assigning its name or resolving the destination.
                // Check both before creating the query or removing its previous loads.
                try
                {
                    SheetCommands.ValidateNewSheetName(sheetName);
                    Range.RangeCommands.ParseCellAddress(targetCellAddress);
                }
                catch (ArgumentException ex)
                {
                    throw new ArgumentException(
                        $"Cannot load Power Query on new worksheet '{sheetName}' at '{targetCellAddress}'. {ex.Message}", ex);
                }
                SheetCommands.EnsureSheetNameAvailable(workbook, sheetName, cancellationToken);
                if (workbook.ProtectStructure)
                    throw new InvalidOperationException($"Workbook structure is protected. Worksheet '{sheetName}' cannot be added.");
                return;
            }

            // Create retains the query definition when loading into an existing sheet fails.
            // Load-to must validate the cell before removing existing destinations.
            if (replacingQueryName is null)
                return;

            destination = ResolveWorksheetLoadCell(sheet, targetCellAddress);
            ValidateWorksheetLoadCell(sheet, destination, targetCellAddress, replacingQueryName, cancellationToken);
        }
        finally
        {
            ComUtilities.Release(ref destination);
            ComUtilities.Release(ref sheet);
            ComUtilities.Release(ref worksheets);
        }
    }

    private static Excel.Worksheet? FindLoadWorksheet(
        Excel.Sheets worksheets, string sheetName, CancellationToken cancellationToken)
    {
        int count = worksheets.Count;
        for (int index = 1; index <= count; index++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            Excel.Worksheet? sheet = null;
            try
            {
                sheet = (Excel.Worksheet)worksheets[index];
                if (string.Equals(sheet.Name, sheetName, StringComparison.OrdinalIgnoreCase))
                {
                    var match = sheet;
                    sheet = null;
                    return match;
                }
            }
            finally
            {
                ComUtilities.Release(ref sheet);
            }
        }

        return null;
    }

    private static Excel.Range ResolveWorksheetLoadCell(Excel.Worksheet sheet, string targetCellAddress)
    {
        Excel.Range? destination = null;
        Excel.Worksheet? destinationSheet = null;
        try
        {
            destination = sheet.Range[targetCellAddress];
            destinationSheet = destination.Worksheet;
            if (Convert.ToInt64((object)destination.CountLarge, CultureInfo.InvariantCulture) != 1 ||
                !ReferenceEquals(destinationSheet, sheet))
            {
                throw new ArgumentException(
                    $"Target cell '{targetCellAddress}' must be one cell on the destination worksheet.",
                    nameof(targetCellAddress));
            }

            var cell = destination;
            destination = null;
            return cell;
        }
        catch (COMException ex)
        {
            throw new InvalidOperationException(
                $"Could not resolve target cell '{targetCellAddress}' on the destination worksheet: {ex.Message}", ex);
        }
        finally
        {
            ComUtilities.Release(ref destinationSheet);
            ComUtilities.Release(ref destination);
        }
    }

    private static void ValidateWorksheetLoadCell(Excel.Worksheet sheet, Excel.Range destination,
        string targetCellAddress, string? replacingQueryName, CancellationToken cancellationToken)
    {
        if (sheet.ProtectContents && !sheet.ProtectionMode)
        {
            throw new InvalidOperationException(
                $"Worksheet '{sheet.Name}' is protected. Unprotect it or choose another destination before loading the query.");
        }

        Excel.ListObjects? tables = null;
        try
        {
            int row = destination.Row;
            int column = destination.Column;
            tables = sheet.ListObjects;
            int count = tables.Count;
            for (int index = 1; index <= count; index++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                Excel.ListObject? table = null;
                Excel.Range? range = null;
                Excel.QueryTable? queryTable = null;
                try
                {
                    table = tables[index];
                    range = table.Range;
                    var (rows, columns) = Range.RangeHelpers.GetDimensions(range);
                    if (row < range.Row || row >= range.Row + rows ||
                        column < range.Column || column >= range.Column + columns)
                        continue;

                    // Allow an existing table only when unload will remove this exact query's table.
                    if (replacingQueryName is not null &&
                        table.SourceType is Excel.XlListObjectSourceType.xlSrcExternal or Excel.XlListObjectSourceType.xlSrcQuery)
                    {
                        queryTable = table.QueryTable;
                        if (queryTable is not null && MatchesWorksheetQueryTable(queryTable, replacingQueryName))
                            return;
                    }

                    throw new InvalidOperationException(
                        $"Cell {targetCellAddress} on sheet '{sheet.Name}' overlaps with an existing table.");
                }
                finally
                {
                    ComUtilities.Release(ref queryTable);
                    ComUtilities.Release(ref range);
                    ComUtilities.Release(ref table);
                }
            }

            if ((object)destination.HasFormula is not bool hasFormula)
                throw new InvalidOperationException($"Could not inspect formulas in target cell '{targetCellAddress}'.");

            if (hasFormula || (object?)destination.Value2 is not null)
            {
                throw new InvalidOperationException(
                    $"Target cell '{targetCellAddress}' on worksheet '{sheet.Name}' already contains data. " +
                    "Choose a different targetCellAddress or clear the existing data first.");
            }
        }
        finally
        {
            ComUtilities.Release(ref tables);
        }
    }

    private static void ApplyLoadDestination(
        Excel.Workbook workbook, PowerQueryOperationResult result, PowerQueryLoadMode mode,
        string? targetSheet, string targetCellAddress, CancellationToken ct)
    {
        if (mode == PowerQueryLoadMode.ConnectionOnly)
        {
            result.RowsLoaded = 0;
        }
        else
        {
            if (mode is PowerQueryLoadMode.LoadToTable or PowerQueryLoadMode.LoadToBoth)
                LoadQueryToWorksheet(workbook, result.QueryName, targetSheet!, targetCellAddress, ct);
            if (mode is PowerQueryLoadMode.LoadToDataModel or PowerQueryLoadMode.LoadToBoth)
            {
                // Both loads need distinct connection names.
                var suffix = mode == PowerQueryLoadMode.LoadToBoth ? " (Data Model)" : null;
                LoadQueryToDataModel(workbook, result.QueryName, suffix, ct);
            }
            ReadLoadMetrics(workbook, result.QueryName, result, ct);
        }
        result.Success = true;
    }

    private static void LoadQueryToWorksheet(
        Excel.Workbook workbook,
        string queryName,
        string sheetName,
        string targetCellAddress,
        CancellationToken cancellationToken)
    {
        Excel.Sheets? worksheets = null;
        Excel.Worksheet? sheet = null;
        Excel.Range? destination = null;
        Excel.Connections? connections = null;
        Excel.WorkbookConnection? connection = null;
        Excel.ListObjects? listObjects = null;
        Excel.ListObject? listObject = null;
        Excel.QueryTable? queryTable = null;

        try
        {
            worksheets = workbook.Worksheets;

            sheet = FindLoadWorksheet(worksheets, sheetName, cancellationToken);
            bool worksheetExists = sheet is not null;
            if (sheet is null)
            {
                sheet = (Excel.Worksheet)worksheets.Add();
                sheet.Name = sheetName;
            }

            destination = ResolveWorksheetLoadCell(sheet, targetCellAddress);
            if (worksheetExists)
                ValidateWorksheetLoadCell(sheet, destination, targetCellAddress, null, cancellationToken);

            // This ensures the connection is named "Query - {queryName}" instead of generic "Connection", "Connection1", etc.
            connections = workbook.Connections;
            string connectionName = $"Query - {queryName}";
            string connectionDescription = $"Connection to the '{queryName}' query in the workbook.";
            string connectionString = $"OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location={queryName}";
            string commandText = $"SELECT * FROM [{queryName}]";

            connection = connections.Add2(
                Name: connectionName,
                Description: connectionDescription,
                ConnectionString: connectionString,
                CommandText: commandText,
                lCmdtype: 2,                    // xlCmdSql
                CreateModelConnection: false,   // Worksheet loading, NOT Data Model
                ImportRelationships: false
            );

            // Step 2: Add ListObject using the connection object (not connection string)
            // This reuses the properly-named connection instead of creating a new generic one
            listObjects = sheet.ListObjects;
            listObject = listObjects.Add(
                Excel.XlListObjectSourceType.xlSrcExternal,
                connection,         // Source: connection object (reuses existing named connection)
                Type.Missing,       // LinkSource
                Excel.XlYesNoGuess.xlYes,
                destination         // Destination: starting cell
            );

            // Configure the QueryTable behind the ListObject
            queryTable = listObject.QueryTable;
            queryTable.CommandType = Excel.XlCmdType.xlCmdSql;
            queryTable.CommandText = $"SELECT * FROM [{queryName}]";
            queryTable.AdjustColumnWidth = true;
            queryTable.PreserveFormatting = true;
            queryTable.BackgroundQuery = false; // Synchronous
            queryTable.RefreshStyle = Excel.XlCellInsertionMode.xlInsertDeleteCells;
            // Excel needs column bindings to remove fields when the source schema shrinks.
            queryTable.PreserveColumnInfo = true;

            // Refresh to materialize the table.
            // Do NOT use EnterLongOperation here: synchronous QueryTable refresh depends on inbound
            // Excel callbacks to complete. Rejecting those callbacks can deadlock the load.
            QueryTableRefreshHelper.RefreshSynchronously(
                queryTable,
                cancellationToken,
                $"Power Query load for '{queryName}'");

            // Name the table after the query for predictable M-code referencing.
            // Without this, Excel auto-assigns a generic name ("Table1", "Table2", etc.)
            // which makes Excel.CurrentWorkbook(){[Name=queryName]}[Content] lookups unreliable.
            string createdTableName = listObject.Name;
            try
            {
                listObject.Name = queryName;
            }
            catch (COMException ex)
            {
                throw new InvalidOperationException(
                    $"Query '{queryName}' loaded into table '{createdTableName}' on worksheet '{sheetName}', " +
                    $"but renaming the table failed: {ex.Message}. The loaded table remains; no changes were rolled back.", ex);
            }
        }
        finally
        {
            ComUtilities.Release(ref queryTable);
            ComUtilities.Release(ref listObject);
            ComUtilities.Release(ref listObjects);
            ComUtilities.Release(ref connection);
            ComUtilities.Release(ref connections);
            ComUtilities.Release(ref destination);
            ComUtilities.Release(ref sheet);
            ComUtilities.Release(ref worksheets);
        }
    }

    private static void LoadQueryToDataModel(
        Excel.Workbook workbook,
        string queryName,
        string? connectionNameSuffix,
        CancellationToken cancellationToken)
    {
        Excel.Connections? connections = null;
        Excel.WorkbookConnection? connection = null;

        try
        {
            connections = workbook.Connections;

            string connectionName = $"Query - {queryName}{connectionNameSuffix}";
            string description = $"Connection to the '{queryName}' query in the workbook.";
            string connectionString = $"OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location={queryName}";
            string commandText = $"\"{queryName}\"";

            connection = connections.Add2(
                Name: connectionName,
                Description: description,
                ConnectionString: connectionString,
                CommandText: commandText,
                lCmdtype: 6, // Data Model command type
                CreateModelConnection: true, // CRITICAL: This loads to Data Model
                ImportRelationships: false
            );

            // Refresh the connection to actually load data into the Data Model.
            // Without this call, the connection is registered but no data is materialized —
            // the table never appears in the Data Model even though success is returned.
            // Do NOT use EnterLongOperation here: synchronous connection.Refresh() can require
            // inbound callbacks from Excel/MashupHost to complete.
            OleMessageFilter.SetPendingCancellationToken(cancellationToken);
            try
            {
                connection.Refresh();
            }
            finally
            {
                OleMessageFilter.ClearPendingCancellationToken();
            }
        }
        finally
        {
            ComUtilities.Release(ref connection);
            ComUtilities.Release(ref connections);
        }
    }

}
