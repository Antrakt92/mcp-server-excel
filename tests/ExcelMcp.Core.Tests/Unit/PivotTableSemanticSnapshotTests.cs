using System.Runtime.InteropServices;
using Sbroenne.ExcelMcp.Core.Commands.PivotTable;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("RequiresExcel", "false")]
[Trait("Category", "Unit")]
[Trait("Feature", "PivotTables")]
[Trait("Layer", "Core")]
[Trait("Speed", "Fast")]
public sealed class PivotTableSemanticSnapshotTests
{
    [Fact]
    public void UnavailableGetter_PreservesTheComDiagnostic()
    {
#pragma warning disable CA2201 // Simulate an Excel COM getter failure without starting Excel.
        var read = PivotTableSnapshotHelpers.TryReadSnapshotProperty<string[]>(
            () => throw new COMException("Selection getter unavailable."));
#pragma warning restore CA2201

        Assert.False(read.Available);
        Assert.Null(read.Value);
        Assert.Equal("Selection getter unavailable.", read.ErrorMessage);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1001)]
    public void MemberLimit_RejectsValuesOutsideSupportedRange(int maxMembers)
    {
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            PivotTableSnapshotHelpers.ValidateMaxMembers(maxMembers));
    }
}
