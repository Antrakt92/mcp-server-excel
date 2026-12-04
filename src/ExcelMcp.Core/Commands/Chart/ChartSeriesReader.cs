using System.Globalization;
using System.Runtime.InteropServices;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.Core.Models;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Commands.Chart;

internal static class ChartSeriesReader
{
    internal static int Count(Excel.Chart chart)
    {
        Excel.SeriesCollection? collection = null;
        try
        {
            collection = (Excel.SeriesCollection)chart.SeriesCollection();
            return collection.Count;
        }
        finally
        {
            ComUtilities.Release(ref collection);
        }
    }

    internal static List<SeriesInfo> Read(Excel.Chart chart, ISet<string>? unavailable = null)
    {
        var result = new List<SeriesInfo>();
        Excel.SeriesCollection? collection = null;
        try
        {
            collection = (Excel.SeriesCollection)chart.SeriesCollection();
            var count = collection.Count;
            for (var index = 1; index <= count; index++)
            {
                Excel.Series? series = null;
                try
                {
                    series = collection.Item(index);
                    object? values = ReadOptional<object?>(() => series.Values, unavailable, "series values");
                    object? categories = ReadOptional<object?>(() => series.XValues, unavailable, "series categories");
                    result.Add(new SeriesInfo
                    {
                        ChartType = (ChartType)Convert.ToInt32(series.ChartType, CultureInfo.InvariantCulture),
                        AxisGroup = ReadOptional<ChartAxisGroup?>(
                            () => (ChartAxisGroup)Convert.ToInt32(series.AxisGroup, CultureInfo.InvariantCulture),
                            unavailable, "series axis group"),
                        Name = series.Name,
                        Values = ToList(values),
                        Categories = ToList(categories)
                    });
                }
                finally
                {
                    ComUtilities.Release(ref series);
                }
            }
            return result;
        }
        finally
        {
            ComUtilities.Release(ref collection);
        }
    }

    internal static T? ReadOptional<T>(Func<T> read, ISet<string>? unavailable, string field)
    {
        try
        {
            return read();
        }
        catch (Exception ex) when (unavailable is not null && ex.HResult == ComErrors.NotImplemented
            && ex is COMException or NotImplementedException)
        {
            unavailable.Add(field);
            return default;
        }
    }

    internal static OperationWarning? ReportUnavailable(ISet<string>? unavailable) =>
        unavailable is { Count: > 0 }
            ? new("ChartDataUnavailable",
                $"Excel does not expose the following chart data: {string.Join(", ", unavailable.Order(StringComparer.Ordinal))}.")
            : null;

    private static List<object?> ToList(object? value) =>
        value switch
        {
            null => [],
            Array array => array.Cast<object?>().ToList(),
            _ => [value]
        };
}
