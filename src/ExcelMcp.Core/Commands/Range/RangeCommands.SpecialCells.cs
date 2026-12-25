using System.Globalization;
using System.Runtime.InteropServices;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands.Range;

public partial class RangeCommands
{
    internal const int MaxVisibleFallbackProbes = 4096;
    internal static Action? VisibleFallbackProbeForTests { get; set; }

    /// <inheritdoc />
    public SpecialCellsResult GetSpecialCells(
        IExcelBatch batch, string sheetName, string rangeAddress, SpecialCellKind cellKind)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(rangeAddress);
        if (!Enum.IsDefined(cellKind))
        {
            throw new ArgumentOutOfRangeException(nameof(cellKind), cellKind, "Unknown cell selector.");
        }

        return batch.Execute((ctx, ct) =>
        {
            Excel.Range? range = null;
            Excel.Worksheet? sheet = null;
            Excel.Areas? areas = null;
            Excel.Range? usedRange = null;
            try
            {
                range = RangeHelpers.ResolveRange(ctx.Book, sheetName, rangeAddress);
                if (range is null)
                {
                    throw new InvalidOperationException(RangeHelpers.GetResolveError(sheetName, rangeAddress));
                }

                sheet = (Excel.Worksheet)range.Parent;
                if (cellKind == SpecialCellKind.Blanks)
                {
                    usedRange = sheet.UsedRange;
                }

                var result = new SpecialCellsResult
                {
                    FilePath = batch.WorkbookPath,
                    SheetName = sheet.Name,
                    RangeAddress = range.Address,
                    CellKind = cellKind
                };
                var matches = new List<SpecialCellArea>();
                areas = range.Areas;
                long totalCells = 0;
                foreach (var (index, uncovered) in SpecialCellScopes(areas, ct))
                {
                    ct.ThrowIfCancellationRequested();
                    Excel.Range? area = null;
                    try
                    {
                        area = areas[index];
                        long count = Convert.ToInt64((object)area.CountLarge, CultureInfo.InvariantCulture);
                        totalCells += uncovered?.Sum(CellCount) ?? count;
                        void AddMatch(Excel.Range match) => AddSpecialCellArea(match, matches, uncovered, ct);

                        // SpecialCells expands a one-cell input to UsedRange.
                        if (count == 1)
                        {
                            if (MatchesCell(area, cellKind))
                            {
                                AddMatch(area);
                            }
                            continue;
                        }

                        if (cellKind == SpecialCellKind.Blanks)
                        {
                            CollectBlankCells(area, usedRange!, sheet, ctx.App, AddMatch, ct);
                        }
                        else if (cellKind == SpecialCellKind.Errors)
                        {
                            CollectSpecialCells(area, Excel.XlCellType.xlCellTypeFormulas,
                                Excel.XlSpecialCellsValue.xlErrors, cellKind, AddMatch, ct);
                            CollectSpecialCells(area, Excel.XlCellType.xlCellTypeConstants,
                                Excel.XlSpecialCellsValue.xlErrors, cellKind, AddMatch, ct,
                                formulaErrors: false);
                        }
                        else
                        {
                            var nativeKind = cellKind switch
                            {
                                SpecialCellKind.Formulas => Excel.XlCellType.xlCellTypeFormulas,
                                SpecialCellKind.Constants => Excel.XlCellType.xlCellTypeConstants,
                                SpecialCellKind.Visible => Excel.XlCellType.xlCellTypeVisible,
                                _ => throw new ArgumentOutOfRangeException(nameof(cellKind))
                            };
                            CollectSpecialCells(area, nativeKind, Type.Missing,
                                cellKind, AddMatch, ct);
                        }
                    }
                    finally
                    {
                        ComUtilities.Release(ref area);
                    }
                }

                foreach (var match in matches.OrderBy(item => item.Row).ThenBy(item => item.Column))
                {
                    result.Areas.Add(match.Address);
                    result.CellCount += match.CellCount;
                }
                if (totalCells <= 0 || result.CellCount > totalCells)
                    throw new InvalidOperationException("Excel returned inconsistent cell counts for the requested range.");
                if (cellKind == SpecialCellKind.Visible)
                    result.Visibility = new CellVisibilitySummary(totalCells, result.CellCount);
                result.Success = true;
                return result;
            }
            finally
            {
                ComUtilities.Release(ref usedRange);
                ComUtilities.Release(ref areas);
                ComUtilities.Release(ref sheet);
                ComUtilities.Release(ref range);
            }
        });
    }

    private static void CollectBlankCells(
        Excel.Range scope, Excel.Range usedRange, Excel.Worksheet sheet,
        Excel.Application app, Action<Excel.Range> addMatch, CancellationToken ct)
    {
        Excel.Range? inside = null;
        Excel.Range? rows = null;
        Excel.Range? columns = null;
        Excel.Range? insideRows = null;
        Excel.Range? insideColumns = null;
        try
        {
            // Native blank discovery omits the part of a request outside UsedRange.
            inside = app.Intersect(scope, usedRange);
            if (inside is null)
            {
                addMatch(scope);
                return;
            }

            if (Convert.ToInt64((object)inside.CountLarge, CultureInfo.InvariantCulture) == 1)
            {
                if (MatchesCell(inside, SpecialCellKind.Blanks))
                {
                    addMatch(inside);
                }
            }
            else
            {
                CollectSpecialCells(inside, Excel.XlCellType.xlCellTypeBlanks,
                    Type.Missing, SpecialCellKind.Blanks, addMatch, ct);
            }

            rows = scope.Rows;
            columns = scope.Columns;
            insideRows = inside.Rows;
            insideColumns = inside.Columns;
            int firstRow = scope.Row;
            int firstColumn = scope.Column;
            int lastRow = firstRow + rows.Count - 1;
            int lastColumn = firstColumn + columns.Count - 1;
            int insideFirstRow = inside.Row;
            int insideFirstColumn = inside.Column;
            int insideLastRow = insideFirstRow + insideRows.Count - 1;
            int insideLastColumn = insideFirstColumn + insideColumns.Count - 1;

            AddBlankRectangle(firstRow, insideFirstRow - 1, firstColumn, lastColumn);
            AddBlankRectangle(insideLastRow + 1, lastRow, firstColumn, lastColumn);
            AddBlankRectangle(insideFirstRow, insideLastRow, firstColumn, insideFirstColumn - 1);
            AddBlankRectangle(insideFirstRow, insideLastRow, insideLastColumn + 1, lastColumn);
        }
        finally
        {
            ComUtilities.Release(ref insideColumns);
            ComUtilities.Release(ref insideRows);
            ComUtilities.Release(ref columns);
            ComUtilities.Release(ref rows);
            ComUtilities.Release(ref inside);
        }

        void AddBlankRectangle(int firstRow, int lastRow, int firstColumn, int lastColumn)
        {
            if (firstRow > lastRow || firstColumn > lastColumn)
            {
                return;
            }
            ct.ThrowIfCancellationRequested();
            Excel.Range? cells = null;
            Excel.Range? firstCell = null;
            Excel.Range? lastCell = null;
            Excel.Range? rectangle = null;
            try
            {
                cells = sheet.Cells;
                firstCell = cells[firstRow, firstColumn];
                lastCell = cells[lastRow, lastColumn];
                rectangle = sheet.Range[firstCell, lastCell];
                addMatch(rectangle);
            }
            finally
            {
                ComUtilities.Release(ref rectangle);
                ComUtilities.Release(ref lastCell);
                ComUtilities.Release(ref firstCell);
                ComUtilities.Release(ref cells);
            }
        }
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "Accepts SpecialCells' ambiguous no-match sentinel only after independently proving that the scope contains no matching cells; otherwise rethrows the original native error.")]
    private static void CollectSpecialCells(
        Excel.Range scope, Excel.XlCellType nativeKind, object valueKind,
        SpecialCellKind cellKind,
        Action<Excel.Range> addMatch, CancellationToken ct, bool formulaErrors = true)
    {
        Excel.Range? selected = null;
        Excel.Areas? selectedAreas = null;
        try
        {
            try
            {
                selected = scope.SpecialCells(nativeKind, valueKind);
            }
            catch (COMException ex) when (ex.HResult == unchecked((int)0x800A03EC))
            {
                // This HRESULT is not specific to "no cells". Prove absence before accepting it.
                bool hasMatches;
                try
                {
                    hasMatches = ContainsMatchingCell(scope, cellKind, ct,
                        cellKind == SpecialCellKind.Errors ? formulaErrors : null);
                }
                catch (Exception verificationError) when (verificationError is not OperationCanceledException)
                {
                    throw new AggregateException("Excel could not select cells or verify that no cells matched.",
                        ex, verificationError);
                }
                if (hasMatches)
                {
                    throw;
                }
                return;
            }

            selectedAreas = selected.Areas;
            int areaCount = selectedAreas.Count;
            for (int index = 1; index <= areaCount; index++)
            {
                ct.ThrowIfCancellationRequested();
                Excel.Range? area = null;
                try
                {
                    area = selectedAreas[index];
                    addMatch(area);
                }
                finally
                {
                    ComUtilities.Release(ref area);
                }
            }
        }
        finally
        {
            ComUtilities.Release(ref selectedAreas);
            ComUtilities.Release(ref selected);
        }
    }

    private static bool ContainsMatchingCell(
        Excel.Range scope, SpecialCellKind cellKind,
        CancellationToken ct, bool? formulaErrors)
    {
        if (cellKind != SpecialCellKind.Visible)
            return ContainsMatchingCellInBulk(scope, cellKind, ct, formulaErrors);
        Excel.Range? entireRows = null;
        Excel.Range? entireColumns = null;
        Excel.Range? rows = null;
        Excel.Range? columns = null;
        try
        {
            ct.ThrowIfCancellationRequested();
            entireRows = scope.EntireRow;
            rows = entireRows.Rows;
            entireColumns = scope.EntireColumn;
            columns = entireColumns.Columns;
            int rowCount = rows.Count;
            int columnCount = columns.Count;
            if (rowCount < 1 || columnCount < 1)
                throw new InvalidOperationException("Excel returned no dimensions for the visibility check.");
            int remaining = MaxVisibleFallbackProbes;

            // A rectangle contains a visible cell exactly when both axes contain a visible member.
            // Excel may return a Boolean for an axis with mixed visibility, so verify each member.
            return rowCount <= columnCount
                ? ContainsVisibleMember(rows, rowCount, ref remaining, ct)
                    && ContainsVisibleMember(columns, columnCount, ref remaining, ct)
                : ContainsVisibleMember(columns, columnCount, ref remaining, ct)
                    && ContainsVisibleMember(rows, rowCount, ref remaining, ct);
        }
        finally
        {
            ComUtilities.Release(ref columns);
            ComUtilities.Release(ref entireColumns);
            ComUtilities.Release(ref rows);
            ComUtilities.Release(ref entireRows);
        }
    }

    private static bool ContainsVisibleMember(Excel.Range members, int count, ref int remaining, CancellationToken ct)
    {
        for (int index = 1; index <= count; index++)
        {
            ct.ThrowIfCancellationRequested();
            if (remaining == 0)
                throw new InvalidOperationException(
                    "Excel could not verify whether the range contains visible cells within the visibility check limit.");
            remaining--;
            Excel.Range? member = null;
            try
            {
                VisibleFallbackProbeForTests?.Invoke();
                member = members[index];
                if (IsVisibleDimension(member))
                    return true;
            }
            finally
            {
                ComUtilities.Release(ref member);
            }
        }
        return false;
    }

    private static bool ContainsMatchingCellInBulk(
        Excel.Range scope, SpecialCellKind cellKind, CancellationToken ct, bool? formulaErrors = null)
    {
        ct.ThrowIfCancellationRequested();
        Excel.Worksheet? sheet = null;
        try
        {
            sheet = (Excel.Worksheet)scope.Parent;
            var address = scope.Address;
            var predicate = cellKind switch
            {
                SpecialCellKind.Errors => $"--ISERROR({address})",
                SpecialCellKind.Formulas => $"--ISFORMULA({address})",
                SpecialCellKind.Constants => $"--NOT(ISFORMULA({address})),--NOT(ISBLANK({address}))",
                SpecialCellKind.Blanks => $"--ISBLANK({address})",
                _ => throw new ArgumentOutOfRangeException(nameof(cellKind))
            };
            if (formulaErrors is { } formulas)
                predicate += formulas ? $",--ISFORMULA({address})" : $",--NOT(ISFORMULA({address}))";
            // Evaluate the cell types in Excel: numeric values can resemble COM error codes.
            object value = sheet.Evaluate($"SUMPRODUCT({predicate})");
            object cellCount = scope.CountLarge;
            double maximumCount = Convert.ToDouble(cellCount, CultureInfo.InvariantCulture);
            if (value is not double count || !double.IsFinite(count)
                || count < 0 || count > maximumCount)
                throw new InvalidOperationException($"Excel could not verify matching cells in '{address}'.");
            return count > 0;
        }
        finally
        {
            ComUtilities.Release(ref sheet);
        }
    }

    private static bool IsVisibleDimension(Excel.Range dimension) =>
        (object?)dimension.Hidden is bool hidden
            ? !hidden
            : throw new InvalidOperationException("Excel could not verify the visibility of a row or column.");

    private static bool MatchesCell(Excel.Range cell, SpecialCellKind cellKind)
    {
        if (cellKind == SpecialCellKind.Visible)
        {
            Excel.Range? row = null;
            Excel.Range? column = null;
            try
            {
                row = cell.EntireRow;
                column = cell.EntireColumn;
                return IsVisibleDimension(row) && IsVisibleDimension(column);
            }
            finally
            {
                ComUtilities.Release(ref column);
                ComUtilities.Release(ref row);
            }
        }
        if (cellKind == SpecialCellKind.Errors)
        {
            return ContainsMatchingCellInBulk(cell, cellKind, CancellationToken.None);
        }

        bool hasFormula = Convert.ToBoolean((object)cell.HasFormula, CultureInfo.InvariantCulture);
        return cellKind switch
        {
            SpecialCellKind.Formulas => hasFormula,
            SpecialCellKind.Constants => !hasFormula && cell.Value2 is not null,
            SpecialCellKind.Blanks => !hasFormula && cell.Value2 is null,
            _ => throw new ArgumentOutOfRangeException(nameof(cellKind))
        };
    }

    private sealed record SpecialCellArea(string Address, int Row, int Column, long CellCount);
}
