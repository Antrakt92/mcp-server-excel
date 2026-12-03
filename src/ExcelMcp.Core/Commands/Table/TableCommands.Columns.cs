using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands.Table;

/// <summary>
/// Table column management operations (add, remove, and rename).
/// </summary>
public partial class TableCommands
{
    private const int MaxTableColumnNameLength = 255;

    /// <inheritdoc />
    public OperationResult AddColumn(IExcelBatch batch, string tableName, string columnName, int? position = null)
    {
        ValidateRequiredTableName(tableName);
        ValidateNewColumnName(columnName, nameof(columnName));

        return batch.Execute((ctx, ct) =>
        {
            Excel.ListObject? table = null;
            Excel.ListColumns? listColumns = null;
            Excel.ListColumn? newColumn = null;
            try
            {
                table = FindTable(ctx.Book, tableName);

                // Check if column already exists
                listColumns = table.ListColumns;
                int columnCount = listColumns.Count;
                for (int i = 1; i <= columnCount; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    Excel.ListColumn? column = null;
                    try
                    {
                        column = listColumns[i];
                        if (string.Equals(column.Name, columnName, StringComparison.OrdinalIgnoreCase))
                        {
                            throw new InvalidOperationException($"Column '{columnName}' already exists in table '{tableName}'");
                        }
                    }
                    finally
                    {
                        ComUtilities.Release(ref column);
                    }
                }

                // Add column at specified position or at the end
                ct.ThrowIfCancellationRequested();
                if (position.HasValue)
                {
                    newColumn = listColumns.Add(Position: position.Value);
                }
                else
                {
                    newColumn = listColumns.Add(); // Adds at end
                }

                newColumn.Name = columnName;

                return new OperationResult { Success = true, FilePath = batch.WorkbookPath };
            }
            finally
            {
                ComUtilities.Release(ref newColumn);
                ComUtilities.Release(ref listColumns);
                ComUtilities.Release(ref table);
            }
        });
    }

    /// <inheritdoc />
    public OperationResult RemoveColumn(IExcelBatch batch, string tableName, string columnName)
    {
        ValidateRequiredTableName(tableName);
        ArgumentException.ThrowIfNullOrWhiteSpace(columnName);

        return batch.Execute((ctx, ct) =>
        {
            Excel.ListObject? table = null;
            Excel.ListColumn? column = null;
            try
            {
                table = FindTable(ctx.Book, tableName);
                column = FindColumn(table, columnName, ct)
                    ?? throw new InvalidOperationException($"Column '{columnName}' not found in table '{tableName}'");

                ct.ThrowIfCancellationRequested();
                column.Delete();

                return new OperationResult { Success = true, FilePath = batch.WorkbookPath };
            }
            finally
            {
                ComUtilities.Release(ref column);
                ComUtilities.Release(ref table);
            }
        });
    }

    /// <inheritdoc />
    public OperationResult RenameColumn(IExcelBatch batch, string tableName, string oldName, string newName)
    {
        ValidateRequiredTableName(tableName);
        ArgumentException.ThrowIfNullOrWhiteSpace(oldName);
        ValidateNewColumnName(newName, nameof(newName));

        return batch.Execute((ctx, ct) =>
        {
            Excel.ListObject? table = null;
            Excel.ListColumn? column = null;
            Excel.ListColumn? existing = null;
            try
            {
                table = FindTable(ctx.Book, tableName);
                column = FindColumn(table, oldName, ct)
                    ?? throw new InvalidOperationException($"Column '{oldName}' not found in table '{tableName}'");

                string currentName = column.Name;
                if (string.Equals(currentName, newName, StringComparison.OrdinalIgnoreCase))
                {
                    return new OperationResult
                    {
                        Success = true,
                        FilePath = batch.WorkbookPath,
                        Warning = string.Equals(currentName, newName, StringComparison.Ordinal) ? null
                            : new OperationWarning("ColumnNameCasePreserved",
                                $"Excel treats case-only table column renames as unchanged. The header remains '{currentName}'.")
                    };
                }

                existing = FindColumn(table, newName, ct);
                if (existing is not null)
                    throw new InvalidOperationException($"Column '{newName}' already exists in table '{tableName}'");

                ct.ThrowIfCancellationRequested();
                column.Name = newName;

                return new OperationResult { Success = true, FilePath = batch.WorkbookPath };
            }
            finally
            {
                ComUtilities.Release(ref existing);
                ComUtilities.Release(ref column);
                ComUtilities.Release(ref table);
            }
        });
    }

    private static void ValidateNewColumnName(string name, string parameterName)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name, parameterName);
        if (name.Length > MaxTableColumnNameLength)
            throw new ArgumentOutOfRangeException(parameterName, $"Table column names cannot exceed {MaxTableColumnNameLength} characters.");
    }
}
