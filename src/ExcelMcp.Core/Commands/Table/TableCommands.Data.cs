using System.Globalization;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Commands.Range;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands.Table;

/// <summary>
/// Table data operations (AppendRows)
/// </summary>
public partial class TableCommands
{
    /// <inheritdoc />
    public OperationResult Append(IExcelBatch batch, string tableName, List<List<object?>>? rows = null, string? rowsFile = null, bool literalText = false)
    {
        ValidateRequiredTableName(tableName);
        var resolvedRows = ParameterTransforms.ResolveValuesOrFile(rows, rowsFile, "rows", literalText);
        if (resolvedRows.Count == 0)
            throw new ArgumentException("No data to append", nameof(rows));
        object[,] values = RangeHelpers.PrepareCellMatrix(resolvedRows, nameof(rows), literalText, out _);

        return batch.Execute((ctx, ct) =>
        {
            Excel.ListObject? table = null;
            Excel.Worksheet? sheet = null;
            Excel.Range? tableRange = null;
            Excel.Range? expandedRange = null;
            Excel.Range? expandedRows = null;
            Excel.Range? currentTableRange = null;
            Excel.ListRows? listRows = null;
            Excel.Range? body = null;
            Excel.Range? bodyCells = null;
            Excel.Range? firstNewCell = null;
            Excel.Range? destination = null;
            bool expansionAttempted = false;
            bool expansionVerified = false;
            bool writeAttempted = false;
            int originalRowCount = 0;
            int expectedRows = 0;

            void WriteRows(Excel.Range target)
            {
                // Resize may have propagated a Text format from the existing table.
                if (!literalText)
                    RangeCommands.ValidateTypedDestinations(target, values, ct);
                ct.ThrowIfCancellationRequested();
                writeAttempted = true;
                target.Value2 = values;
            }

            try
            {
                table = FindTable(ctx.Book, tableName);
                sheet = (Excel.Worksheet)table.Parent;
                tableRange = table.Range;
                var (tableHeight, columnCount) = RangeHelpers.GetDimensions(tableRange);
                if (values.GetLength(1) != columnCount)
                    throw new ArgumentException(
                        $"Append row 1 must have {columnCount} columns to match table '{tableName}'.", nameof(rows));

                listRows = table.ListRows;
                originalRowCount = listRows.Count;
                bool showTotals = table.ShowTotals;
                bool showHeaders = originalRowCount == 0 && !showTotals && table.ShowHeaders;
                int tableFirstRow = tableRange.Row;
                // An empty table's Range can include its blank insert row, which ListRows excludes.
                int dataAndHeaderHeight = originalRowCount == 0 && !showTotals
                    ? (showHeaders ? 1 : 0)
                    : tableHeight;
                int lastTableRow = tableFirstRow + dataAndHeaderHeight - 1;
                int firstColumn = tableRange.Column;
                int rowsToAdd = values.GetLength(0);
                // The totals row moves on resize. Its current format does not describe
                // the new data row, so validate that destination only after resize.
                EnsureAppendSpace(ctx, sheet, lastTableRow, firstColumn, rowsToAdd, columnCount,
                    literalText || showTotals ? null : values, ct);
                ct.ThrowIfCancellationRequested();

                expandedRange = tableRange.Resize[dataAndHeaderHeight + rowsToAdd, columnCount];
                ct.ThrowIfCancellationRequested();
                expectedRows = originalRowCount + rowsToAdd;
                expansionAttempted = true;
                table.Resize(expandedRange);
                if (expectedRows == 1 && originalRowCount == 0 && !showTotals && listRows.Count == 0)
                {
                    // Excel may keep a blank insert row outside ListRows. Write the
                    // supplied data only to the checked row, then verify the table again.
                    if (!Enumerable.Range(1, columnCount).Any(column => values[1, column] is not string { Length: 0 }))
                        throw new InvalidOperationException("Excel did not create a data row in the empty table. Include at least one value in its first appended row.");

                    EnsureAppendSpace(ctx, sheet, lastTableRow, firstColumn, rowsToAdd, columnCount, null, ct);
                    expandedRows = expandedRange.Rows;
                    destination = expandedRows[dataAndHeaderHeight + 1, Type.Missing];
                    if (RangeHelpers.GetDimensions(destination) != (1, columnCount)
                        || destination.Row != lastTableRow + 1 || destination.Column != firstColumn)
                        throw new InvalidOperationException("Excel did not return the requested first append row.");
                    WriteRows(destination);

                    // Excel may auto-expand or run a workbook handler during the write.
                    // Do not resize over either change. Retry only the original zero-row shape.
                    if (listRows.Count == 0)
                    {
                        currentTableRange = table.Range;
                        var currentDimensions = RangeHelpers.GetDimensions(currentTableRange);
                        if (!string.Equals(table.Name, tableName, StringComparison.OrdinalIgnoreCase)
                            || table.ShowHeaders != showHeaders || table.ShowTotals != showTotals
                            || currentTableRange.Row != tableFirstRow || currentTableRange.Column != firstColumn
                            || expandedRange.Row != tableFirstRow || expandedRange.Column != firstColumn
                            || RangeHelpers.GetDimensions(expandedRange) != (dataAndHeaderHeight + 1, columnCount)
                            || currentDimensions.Columns != columnCount || currentDimensions.Rows > dataAndHeaderHeight + 1)
                            throw new InvalidOperationException("Excel changed the table before the first append row could be verified.");

                        ct.ThrowIfCancellationRequested();
                        table.Resize(expandedRange);
                    }
                }

                body = table.DataBodyRange;
                int actualRows = listRows.Count;
                var bodySize = body is null ? (Rows: 0, Columns: 0) : RangeHelpers.GetDimensions(body);
                bool actualTotals = table.ShowTotals;
                if (actualRows != expectedRows || bodySize != (expectedRows, columnCount) || actualTotals != showTotals)
                    throw new InvalidOperationException(
                        $"Excel returned {actualRows} table rows and a {bodySize.Rows} by {bodySize.Columns} data range " +
                        $"(totals visible: {actualTotals}); expected {expectedRows} rows and {columnCount} columns " +
                        $"(totals visible: {showTotals}).");
                expansionVerified = true;

                bodyCells = body!.Cells;
                firstNewCell = bodyCells[originalRowCount + 1, 1];
                if (firstNewCell.Row != lastTableRow + (showTotals ? 0 : 1) || firstNewCell.Column != firstColumn)
                    throw new InvalidOperationException("Excel moved the new data rows outside the expected append location.");

                if (!writeAttempted)
                {
                    destination = firstNewCell.Resize[rowsToAdd, columnCount];
                    WriteRows(destination);
                }
                return new OperationResult { Success = true, FilePath = batch.WorkbookPath };
            }
            catch (Exception ex) when (expansionAttempted)
            {
                string state = writeAttempted
                    ? "Writing the new rows began. Their values may have changed."
                    : "Writing the supplied values did not begin. Excel may have filled formulas in the new rows.";
                throw new TableAppendException(
                    $"Append to table '{tableName}' failed after table expansion began. " +
                    $"{state} Inspect the table before retrying. {ex.Message}",
                    new(tableName, originalRowCount, expectedRows, expansionVerified, writeAttempted), ex);
            }
            finally
            {
                ComUtilities.Release(ref destination);
                ComUtilities.Release(ref firstNewCell);
                ComUtilities.Release(ref bodyCells);
                ComUtilities.Release(ref body);
                ComUtilities.Release(ref currentTableRange);
                ComUtilities.Release(ref expandedRows);
                ComUtilities.Release(ref expandedRange);
                ComUtilities.Release(ref listRows);
                ComUtilities.Release(ref tableRange);
                ComUtilities.Release(ref sheet);
                ComUtilities.Release(ref table);
            }
        });
    }

    private static void EnsureAppendSpace(ExcelContext context, Excel.Worksheet sheet, int lastTableRow,
        int firstColumn, int rowsToAdd, int columnCount, object[,]? typedValues, CancellationToken ct)
    {
        Excel.Range? sheetRows = null;
        Excel.Range? cells = null;
        Excel.Range? anchor = null;
        Excel.Range? expansion = null;
        Excel.WorksheetFunction? functions = null;
        try
        {
            sheetRows = sheet.Rows;
            if ((long)lastTableRow + rowsToAdd > sheetRows.Count)
                throw new ArgumentException("The requested table append exceeds the worksheet row boundary.");

            cells = sheet.Cells;
            anchor = cells[lastTableRow + 1, firstColumn];
            expansion = anchor.Resize[rowsToAdd, columnCount];
            functions = context.App.WorksheetFunction;
            if (RangeMergeDiscovery.GetMergeCellsState((object)expansion.MergeCells) != false ||
                functions.CountA(expansion) != 0)
            {
                throw new OperationFailureException(
                    OperationFailureCategory.Conflict,
                    $"Table expansion would reach occupied or merged cells on worksheet '{sheet.Name}' at {expansion.Address}.");
            }
            if (typedValues is not null)
                RangeCommands.ValidateTypedDestinations(expansion, typedValues, ct);
        }
        finally
        {
            ComUtilities.Release(ref functions);
            ComUtilities.Release(ref expansion);
            ComUtilities.Release(ref anchor);
            ComUtilities.Release(ref cells);
            ComUtilities.Release(ref sheetRows);
        }
    }

    /// <inheritdoc />
    public TableDataResult GetData(IExcelBatch batch, string tableName, bool visibleOnly)
    {
        ValidateRequiredTableName(tableName);

        var result = new TableDataResult
        {
            FilePath = batch.WorkbookPath,
            TableName = tableName
        };

        return batch.Execute((ctx, ct) =>
        {
            Excel.ListObject? table = null;
            Excel.ListColumns? listColumns = null;
            Excel.Range? dataBodyRange = null;
            Excel.Range? entireBodyRows = null;
            Excel.Range? worksheetRows = null;
            try
            {
                table = FindTable(ctx.Book, tableName);
                dataBodyRange = table.DataBodyRange;
                var size = dataBodyRange is null ? (Rows: 0, Columns: 0) : RangeHelpers.GetDimensions(dataBodyRange);
                BoundedRangeValueReader.EnsureCellLimit(size);

                listColumns = table.ListColumns;
                int columnCount = listColumns.Count;
                if (dataBodyRange is not null && size.Columns != columnCount)
                    throw new InvalidOperationException("Excel returned a table body whose column count differs from its headers.");
                result.ColumnCount = columnCount;
                var budget = new RangeReadBudget();
                budget.AddScalar(result.FilePath);
                budget.AddScalar(tableName);

                if (dataBodyRange is { } body)
                {
                    Func<int, bool>? includeRow = null;
                    if (visibleOnly)
                    {
                        ct.ThrowIfCancellationRequested();
                        entireBodyRows = body.EntireRow;
                        var rows = entireBodyRows.Rows;
                        worksheetRows = rows;
                        if (rows.Count != size.Rows)
                            throw new InvalidOperationException("Excel returned a worksheet row count that differs from the table body.");

                        // Aggregate Hidden can misreport mixed visibility. Read each actual
                        // worksheet row through the one-based Rows collection.
                        includeRow = row => IsWorksheetRowVisible(rows, row + 1);
                    }

                    (string SheetName, int Row, int Column)? origin = null;
                    result.Data = BoundedRangeValueReader.Read(ctx, body, size, budget, ct, includeRow,
                        reportError: error =>
                        {
                            // Resolve the source once, only when a returned row has an actual error.
                            var (sheetName, firstRow, firstColumn) = origin ??= GetDataOrigin(body);
                            string address = GetAbsoluteAddress(firstColumn + error.ColumnOffset, firstRow + error.SourceRowOffset);
                            budget.ReserveRecord(6);
                            budget.AddScalar(sheetName);
                            budget.AddScalar(address);
                            budget.AddScalar(error.ErrorName);
                            result.CellErrors.Add(new(error.OutputRowOffset + 1, error.ColumnOffset + 1,
                                sheetName, address, error.ErrorCode, error.ErrorName));
                        });
                }

                for (int i = 1; i <= columnCount; i++)
                {
                    Excel.ListColumn? column = null;
                    try
                    {
                        column = listColumns[i];
                        string? columnName = column.Name;
                        if (!string.IsNullOrEmpty(columnName))
                        {
                            budget.AddScalar(columnName);
                            result.Headers.Add(columnName);
                        }
                    }
                    finally
                    {
                        ComUtilities.Release(ref column);
                    }
                }

                result.RowCount = result.Data.Count;
                result.Success = true;
                return result;
            }
            finally
            {
                ComUtilities.Release(ref worksheetRows);
                ComUtilities.Release(ref entireBodyRows);
                ComUtilities.Release(ref listColumns);
                ComUtilities.Release(ref dataBodyRange);
                ComUtilities.Release(ref table);
            }
        });
    }

    private static (string SheetName, int Row, int Column) GetDataOrigin(Excel.Range body)
    {
        Excel.Worksheet? sheet = null;
        try
        {
            sheet = body.Worksheet;
            return (sheet.Name, body.Row, body.Column);
        }
        finally
        {
            ComUtilities.Release(ref sheet);
        }
    }

    private static bool IsWorksheetRowVisible(Excel.Range rows, int index)
    {
        Excel.Range? row = null;
        try
        {
            row = rows[index];
            object? hiddenValue = row.Hidden;
            bool hidden = hiddenValue switch
            {
                bool b => b,
                null => false,
                string s when bool.TryParse(s, out var parsed) => parsed,
                IConvertible convertible => convertible.ToBoolean(CultureInfo.InvariantCulture),
                _ => false
            };

            return !hidden;
        }
        finally
        {
            ComUtilities.Release(ref row);
        }
    }
}
