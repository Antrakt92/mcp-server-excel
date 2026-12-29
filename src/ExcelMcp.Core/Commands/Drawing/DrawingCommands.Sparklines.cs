using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands.Drawing;

public sealed partial class DrawingCommands
{
    /// <inheritdoc />
    public SparklineListResult ListSparklines(IExcelBatch batch, string sheetName)
    {
        return batch.Execute((ctx, ct) =>
        {
            Excel.Worksheet? sheet = null;
            Excel.Range? cells = null;
            Excel.SparklineGroups? groups = null;
            try
            {
                sheet = WorksheetLookup.Require(ctx.Book, sheetName);
                cells = sheet.Cells;
                groups = cells.SparklineGroups;
                var result = new SparklineListResult
                {
                    Success = true,
                    FilePath = batch.WorkbookPath
                };

                int count = groups.Count;
                for (var index = 1; index <= count; index++)
                {
                    ct.ThrowIfCancellationRequested();
                    Excel.SparklineGroup? group = null;
                    try
                    {
                        group = groups[index];
                        result.Sparklines.Add(ReadSparkline(group, sheetName));
                    }
                    finally
                    {
                        ComUtilities.Release(ref group);
                    }
                }

                return result;
            }
            finally
            {
                ComUtilities.Release(ref groups);
                ComUtilities.Release(ref cells);
                ComUtilities.Release(ref sheet);
            }
        });
    }

    /// <inheritdoc />
    public SparklineResult GetSparkline(IExcelBatch batch, string sheetName, string locationRange)
    {
        return batch.Execute((ctx, ct) =>
        {
            var locationAddress = ResolveSparklineLocationAddress(locationRange, sheetName, ctx.Book);
            Excel.Worksheet? sheet = null;
            Excel.Range? cells = null;
            Excel.SparklineGroups? groups = null;
            Excel.SparklineGroup? group = null;
            try
            {
                sheet = WorksheetLookup.Require(ctx.Book, sheetName);
                cells = sheet.Cells;
                groups = cells.SparklineGroups;
                group = FindSparklineGroup(groups, locationAddress, ct)
                    ?? throw new InvalidOperationException($"Sparkline at '{locationRange}' not found on sheet '{sheetName}'.");
                return CreateSparklineResult(batch.WorkbookPath, ReadSparkline(group, sheetName));
            }
            finally
            {
                ComUtilities.Release(ref group);
                ComUtilities.Release(ref groups);
                ComUtilities.Release(ref cells);
                ComUtilities.Release(ref sheet);
            }
        });
    }

    /// <inheritdoc />
    public SparklineResult AddSparkline(
        IExcelBatch batch,
        string sheetName,
        string sourceRange,
        string locationRange,
        DrawingSparklineType sparklineType = DrawingSparklineType.Line,
        string? lineColor = null,
        bool showMarkers = false)
    {
        ValidateColors(null, null, lineColor);
        return batch.Execute((ctx, ct) =>
        {
            var locationAddress = ResolveSparklineLocationAddress(locationRange, sheetName, ctx.Book);
            Excel.Worksheet? sheet = null;
            Excel.Range? location = null;
            Excel.SparklineGroups? groups = null;
            Excel.SparklineGroup? group = null;
            try
            {
                sheet = WorksheetLookup.Require(ctx.Book, sheetName);
                location = sheet.Range[locationAddress];
                groups = location.SparklineGroups;
                if (groups.Count > 0)
                {
                    throw new InvalidOperationException($"Range '{locationRange}' already contains a sparkline.");
                }

                ct.ThrowIfCancellationRequested();
                group = groups.Add((Excel.XlSparkType)sparklineType, QualifyRange(sheetName, sourceRange));
                ApplySparklineFormatting(group, lineColor, showMarkers);
                return CreateSparklineResult(batch.WorkbookPath, ReadSparkline(group, sheetName));
            }
            finally
            {
                ComUtilities.Release(ref group);
                ComUtilities.Release(ref groups);
                ComUtilities.Release(ref location);
                ComUtilities.Release(ref sheet);
            }
        });
    }

    /// <inheritdoc />
    public SparklineResult UpdateSparkline(
        IExcelBatch batch,
        string sheetName,
        string locationRange,
        string? sourceRange = null,
        DrawingSparklineType? sparklineType = null,
        string? lineColor = null,
        bool? showMarkers = null)
    {
        ValidateColors(null, null, lineColor);
        return batch.Execute((ctx, ct) =>
        {
            var locationAddress = ResolveSparklineLocationAddress(locationRange, sheetName, ctx.Book);
            Excel.Worksheet? sheet = null;
            Excel.Range? cells = null;
            Excel.SparklineGroups? groups = null;
            Excel.SparklineGroup? group = null;
            try
            {
                sheet = WorksheetLookup.Require(ctx.Book, sheetName);
                cells = sheet.Cells;
                groups = cells.SparklineGroups;
                group = FindSparklineGroup(groups, locationAddress, ct)
                    ?? throw new InvalidOperationException($"Sparkline at '{locationRange}' not found on sheet '{sheetName}'.");

                ct.ThrowIfCancellationRequested();
                if (sourceRange != null)
                {
                    group.ModifySourceData(QualifyRange(sheetName, sourceRange));
                }

                if (sparklineType.HasValue)
                {
                    group.Type = (Excel.XlSparkType)sparklineType.Value;
                }

                ApplySparklineFormatting(group, lineColor, showMarkers);
                return CreateSparklineResult(batch.WorkbookPath, ReadSparkline(group, sheetName));
            }
            finally
            {
                ComUtilities.Release(ref group);
                ComUtilities.Release(ref groups);
                ComUtilities.Release(ref cells);
                ComUtilities.Release(ref sheet);
            }
        });
    }

    /// <inheritdoc />
    public OperationResult DeleteSparkline(IExcelBatch batch, string sheetName, string locationRange)
    {
        return batch.Execute((ctx, ct) =>
        {
            var locationAddress = ResolveSparklineLocationAddress(locationRange, sheetName, ctx.Book);
            Excel.Worksheet? sheet = null;
            Excel.Range? cells = null;
            Excel.SparklineGroups? groups = null;
            Excel.SparklineGroup? group = null;
            try
            {
                sheet = WorksheetLookup.Require(ctx.Book, sheetName);
                cells = sheet.Cells;
                groups = cells.SparklineGroups;
                group = FindSparklineGroup(groups, locationAddress, ct)
                    ?? throw new InvalidOperationException($"Sparkline at '{locationRange}' not found on sheet '{sheetName}'.");
                ct.ThrowIfCancellationRequested();
                group.Delete();
                return new OperationResult
                {
                    Success = true,
                    FilePath = batch.WorkbookPath,
                    Action = "delete-sparkline"
                };
            }
            finally
            {
                ComUtilities.Release(ref group);
                ComUtilities.Release(ref groups);
                ComUtilities.Release(ref cells);
                ComUtilities.Release(ref sheet);
            }
        });
    }

    private static Excel.SparklineGroup? FindSparklineGroup(Excel.SparklineGroups groups, string locationAddress, CancellationToken ct)
    {
        var normalizedTarget = RemoveAbsoluteMarkers(locationAddress);
        int count = groups.Count;
        for (var index = 1; index <= count; index++)
        {
            ct.ThrowIfCancellationRequested();
            Excel.SparklineGroup? group = null;
            Excel.Range? location = null;
            try
            {
                group = groups[index];
                location = group.Location;
                if (string.Equals(GetRangeAddress(location), normalizedTarget, StringComparison.OrdinalIgnoreCase))
                {
                    var found = group;
                    group = null;
                    return found;
                }
            }
            finally
            {
                ComUtilities.Release(ref location);
                ComUtilities.Release(ref group);
            }
        }

        return null;
    }

    private static SparklineInfo ReadSparkline(Excel.SparklineGroup group, string sheetName)
    {
        Excel.Range? location = null;
        Excel.FormatColor? seriesColor = null;
        Excel.SparkPoints? points = null;
        Excel.SparkColor? markers = null;
        try
        {
            location = group.Location;
            seriesColor = group.SeriesColor;
            points = group.Points;
            markers = points.Markers;
            return new SparklineInfo
            {
                SheetName = sheetName,
                LocationRange = GetRangeAddress(location),
                SourceRange = FormatSparklineSource(group.SourceData, sheetName),
                SparklineType = (DrawingSparklineType)group.Type,
                LineColor = FormatColor(Convert.ToInt32((object)seriesColor.Color, System.Globalization.CultureInfo.InvariantCulture)),
                ShowMarkers = markers.Visible
            };
        }
        finally
        {
            ComUtilities.Release(ref markers);
            ComUtilities.Release(ref points);
            ComUtilities.Release(ref seriesColor);
            ComUtilities.Release(ref location);
        }
    }

    private static void ApplySparklineFormatting(Excel.SparklineGroup group, string? lineColor, bool? showMarkers)
    {
        Excel.FormatColor? seriesColor = null;
        Excel.SparkPoints? points = null;
        Excel.SparkColor? markers = null;
        try
        {
            if (lineColor != null)
            {
                seriesColor = group.SeriesColor;
                seriesColor.Color = ParseColor(lineColor);
            }

            if (showMarkers.HasValue)
            {
                points = group.Points;
                markers = points.Markers;
                markers.Visible = showMarkers.Value;
            }
        }
        finally
        {
            ComUtilities.Release(ref markers);
            ComUtilities.Release(ref points);
            ComUtilities.Release(ref seriesColor);
        }
    }

    private static SparklineResult CreateSparklineResult(string filePath, SparklineInfo sparkline)
    {
        return new SparklineResult
        {
            Success = true,
            FilePath = filePath,
            Sparkline = sparkline
        };
    }

    private static string QualifyRange(string sheetName, string range)
    {
        var value = range.Trim().TrimStart('=');
        if (value.Contains('!'))
        {
            return value;
        }

        return $"'{sheetName.Replace("'", "''", StringComparison.Ordinal)}'!{value}";
    }

    private static string GetRangeAddress(Excel.Range range)
    {
        return range.Address[false, false, Excel.XlReferenceStyle.xlA1];
    }

    internal static string FormatSparklineSource(string source, string destinationSheet)
    {
        var value = source.Trim().TrimStart('=');
        var separator = value.LastIndexOf('!');
        if (separator < 0)
            return RemoveAbsoluteMarkers(value);

        var address = RemoveAbsoluteMarkers(value[(separator + 1)..]);
        return string.Equals(UnquoteSparklineQualifier(value[..separator]), destinationSheet, StringComparison.OrdinalIgnoreCase)
            ? address
            : value[..(separator + 1)] + address;
    }

    private static string ResolveSparklineLocationAddress(string locationRange, string sheetName, Excel.Workbook workbook)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(locationRange);
        var value = locationRange.Trim().TrimStart('=');
        var separator = value.LastIndexOf('!');
        if (separator < 0)
            return value;
        var qualifier = UnquoteSparklineQualifier(value[..separator]);
        if (!string.Equals(qualifier, sheetName, StringComparison.OrdinalIgnoreCase) &&
            !(qualifier.StartsWith('[') &&
              string.Equals(qualifier, $"[{workbook.Name}]{sheetName}", StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException("The sparkline location must refer to the selected worksheet in the current workbook.", nameof(locationRange));
        return value[(separator + 1)..];
    }

    private static string UnquoteSparklineQualifier(string qualifier)
    {
        if (qualifier.Length >= 2 && qualifier[0] == '\'' && qualifier[^1] == '\'')
            qualifier = qualifier[1..^1].Replace("''", "'", StringComparison.Ordinal);
        return qualifier;
    }

    private static string RemoveAbsoluteMarkers(string address) =>
        address.Replace("$", string.Empty, StringComparison.Ordinal);
}
