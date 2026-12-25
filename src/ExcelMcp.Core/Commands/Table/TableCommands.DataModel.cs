using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands.Table;

/// <summary>
/// Table Data Model integration operations (AddToDataModel)
/// </summary>
public partial class TableCommands
{
    /// <inheritdoc />
    public AddToDataModelResult AddToDataModel(IExcelBatch batch, string tableName, bool stripBracketColumnNames = false)
    {
        ValidateRequiredTableName(tableName);

        return batch.Execute((ctx, ct) =>
        {
            Excel.ListObject? table = null;
            Excel.Model? model = null;
            Excel.ModelTables? modelTables = null;
            bool renameStarted = false;
            try
            {
                table = FindTable(ctx.Book, tableName);
                string actualTableName = table.Name;

                // Data Model is always available in Excel 2013+ (no need to check)
                model = ctx.Book.Model;
                modelTables = model.ModelTables;

                // Check if table is already in the Data Model via ModelTables
                for (int i = 1; i <= modelTables.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    Excel.ModelTable? modelTable = null;
                    try
                    {
                        modelTable = modelTables.Item(i);
                        string sourceTableName = modelTable.SourceName;
                        if (string.Equals(sourceTableName, actualTableName, StringComparison.OrdinalIgnoreCase) ||
                            sourceTableName.EndsWith($"[{actualTableName}]", StringComparison.OrdinalIgnoreCase))
                        {
                            throw new InvalidOperationException($"Table '{tableName}' is already in the Data Model");
                        }
                    }
                    finally
                    {
                        ComUtilities.Release(ref modelTable);
                    }
                }

                string[] headers = ReadModelSourceHeaders(table, ct);
                string[] bracketColumns = headers.Where(name => name.Contains('[') || name.Contains(']')).ToArray();
                string[]? stripped = stripBracketColumnNames && bracketColumns.Length > 0
                    ? PlanStrippedHeaders(headers)
                    : null;
                string commandText = $"{ctx.Book.Name}!{actualTableName}";
                string connectionName = $"WorkbookConnection_{commandText}";
                string connectionString = $"WORKSHEET;{ctx.Book.Path}";

                Excel.Connections? workbookConnections = null;
                Excel.WorkbookConnection? newConnection = null;
                try
                {
                    workbookConnections = ctx.Book.Connections;

                    // Excel can return an empty model SourceName for an existing worksheet connection.
                    for (int i = 1; i <= workbookConnections.Count; i++)
                    {
                        ct.ThrowIfCancellationRequested();
                        Excel.WorkbookConnection? conn = null;
                        try
                        {
                            conn = workbookConnections[i];
                            if (string.Equals(conn.Name, connectionName, StringComparison.OrdinalIgnoreCase))
                            {
                                throw new InvalidOperationException($"Table '{tableName}' is already in the Data Model");
                            }
                        }
                        finally
                        {
                            ComUtilities.Release(ref conn);
                        }
                    }

                    if (stripped is not null)
                    {
                        ct.ThrowIfCancellationRequested();
                        renameStarted = true;
                        ApplyStrippedHeaders(table, headers, stripped, ct);
                    }

                    ct.ThrowIfCancellationRequested();
                    newConnection = workbookConnections.Add2(
                        connectionName,
                        $"Excel Table: {actualTableName}",
                        connectionString,
                        commandText,
                        (int)Excel.XlCmdType.xlCmdExcel,
                        true,  // CreateModelConnection
                        false  // ImportRelationships
                    );
                }
                finally
                {
                    ComUtilities.Release(ref newConnection);
                    ComUtilities.Release(ref workbookConnections);
                }

                var result = new AddToDataModelResult { Success = true, FilePath = batch.WorkbookPath };
                if (stripped is not null)
                    result.BracketColumnsRenamed = bracketColumns;
                else if (bracketColumns.Length > 0)
                    result.BracketColumnsFound = bracketColumns;
                return result;
            }
            catch (Exception ex) when (renameStarted && CreatedObjectFailure.CanReport(ex))
            {
                throw new InvalidOperationException(
                    $"Adding table '{tableName}' to the Data Model failed during or after header changes. " +
                    $"Inspect the source headers and model before retrying. {ex.Message}", ex);
            }
            finally
            {
                // Release COM objects
                ComUtilities.Release(ref modelTables);
                ComUtilities.Release(ref model);
                ComUtilities.Release(ref table);
            }
        });
    }

    private static string[] ReadModelSourceHeaders(Excel.ListObject table, CancellationToken ct)
    {
        Excel.ListColumns? listColumns = null;
        try
        {
            listColumns = table.ListColumns;
            var headers = new string[listColumns.Count];
            for (int i = 0; i < headers.Length; i++)
            {
                ct.ThrowIfCancellationRequested();
                Excel.ListColumn? col = null;
                try
                {
                    col = listColumns[i + 1];
                    headers[i] = col.Name;
                }
                finally
                {
                    ComUtilities.Release(ref col);
                }
            }
            return headers;
        }
        finally
        {
            ComUtilities.Release(ref listColumns);
        }
    }

    private static string[] PlanStrippedHeaders(string[] headers)
    {
        var unique = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var stripped = new string[headers.Length];
        for (int i = 0; i < headers.Length; i++)
        {
            string name = headers[i].Replace("[", string.Empty).Replace("]", string.Empty);
            if (string.IsNullOrWhiteSpace(name))
                throw new InvalidOperationException($"Removing brackets from column '{headers[i]}' would leave an empty header.");
            if (!unique.Add(name))
                throw new InvalidOperationException($"Removing brackets would create a duplicate column header '{name}'.");
            stripped[i] = name;
        }
        return stripped;
    }

    private static void ApplyStrippedHeaders(
        Excel.ListObject table, string[] headers, string[] stripped, CancellationToken ct)
    {
        Excel.ListColumns? listColumns = null;
        try
        {
            listColumns = table.ListColumns;
            for (int i = 0; i < headers.Length; i++)
            {
                if (headers[i] == stripped[i])
                    continue;
                ct.ThrowIfCancellationRequested();
                Excel.ListColumn? col = null;
                try
                {
                    col = listColumns[i + 1];
                    if (col.Name != headers[i])
                        throw new InvalidOperationException($"Column {i + 1} changed before it could be renamed.");
                    col.Name = stripped[i];
                }
                finally
                {
                    ComUtilities.Release(ref col);
                }
            }
        }
        finally
        {
            ComUtilities.Release(ref listColumns);
        }

        if (!ReadModelSourceHeaders(table, ct).SequenceEqual(stripped, StringComparer.Ordinal))
            throw new InvalidOperationException("Excel did not retain the requested column headers. The model connection was not created.");
    }
}

