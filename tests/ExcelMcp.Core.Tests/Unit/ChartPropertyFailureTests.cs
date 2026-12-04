using System.Runtime.InteropServices;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.Core.Commands.Chart;
using Sbroenne.ExcelMcp.Core.Models;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

// Native getter failures cannot be induced reliably in Excel; inject them at this boundary.
[Trait("Category", "Unit")]
[Trait("Layer", "Core")]
[Trait("Feature", "Chart")]
[Trait("RequiresExcel", "false")]
public sealed class ChartPropertyFailureTests
{
#pragma warning disable CA2201 // Inject exact native getter failures without starting Excel.
    [Fact]
    public void ChartDetectionDoesNotMisclassifyUnexpectedNativeFailure()
    {
        var failure = new COMException("Excel rejected the read.", unchecked((int)0x800A03EC));

        Assert.Same(failure, Assert.Throws<COMException>(() =>
            PivotChartStrategy.HasPivotLayout(() => throw failure)));
    }

    [Fact]
    public void ChartDetectionToleratesOnlyKnownMissingMember()
    {
        var failure = new COMException("No member.", unchecked((int)0x80020003));

        Assert.False(PivotChartStrategy.HasPivotLayout(() => throw failure));
    }

    [Fact]
    public void ChartDetectionToleratesManagedNativeNotImplemented()
    {
        var failure = Assert.IsType<NotImplementedException>(
            Marshal.GetExceptionForHR(ComErrors.NotImplemented, new IntPtr(-1)));

        Assert.False(PivotChartStrategy.HasPivotLayout(() => throw failure));
    }

    [Fact]
    public void OptionalSunburstDataReportsOnlyUnavailableGetters()
    {
        var unavailable = new HashSet<string>(StringComparer.Ordinal);
        var failure = new NotImplementedException();
        Assert.Null(ChartSeriesReader.ReadOptional<ChartAxisGroup?>(
            () => throw failure, unavailable, "series axis group"));
        Assert.Null(ChartSeriesReader.ReadOptional<string?>(() => throw failure, unavailable, "source range"));
        Assert.Equal("Revenue", ChartSeriesReader.ReadOptional(() => "Revenue", unavailable, "series name"));

        var warning = Assert.IsType<OperationWarning>(
            ChartSeriesReader.ReportUnavailable(unavailable));
        Assert.Equal("ChartDataUnavailable", warning.Code);
        Assert.Equal("Excel does not expose the following chart data: series axis group, source range.", warning.Message);
        Assert.Null(ChartSeriesReader.ReportUnavailable(new HashSet<string>()));
    }

    [Fact]
    public void OptionalReadPreservesUnexpectedNativeFailureOrStrictBehavior()
    {
        var unavailable = new HashSet<string>(StringComparer.Ordinal);
        var unexpected = new COMException("Excel rejected the read.", unchecked((int)0x800A03EC));
        Assert.Same(unexpected, Assert.Throws<COMException>(() =>
            ChartSeriesReader.ReadOptional<string?>(() => throw unexpected, unavailable, "source range")));
        Assert.Empty(unavailable);

        var unsupported = new NotImplementedException();
        Assert.Same(unsupported, Assert.Throws<NotImplementedException>(() =>
            ChartSeriesReader.ReadOptional<string?>(() => throw unsupported, null, "source range")));
    }

    [Fact]
    public void ChartDetectionWithoutPivotLayoutReturnsFalse()
    {
        Assert.False(PivotChartStrategy.HasPivotLayout(() => null));
    }
#pragma warning restore CA2201
}
