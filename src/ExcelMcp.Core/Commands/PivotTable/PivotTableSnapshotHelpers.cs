using System.Runtime.InteropServices;

namespace Sbroenne.ExcelMcp.Core.Commands.PivotTable;

internal static class PivotTableSnapshotHelpers
{
    internal const int DefaultMaxSelectedMembers = 100;
    internal const int MaximumMaxSelectedMembers = 1000;

    internal static void ValidateMaxMembers(int maxMembers)
    {
        if (maxMembers is < 1 or > MaximumMaxSelectedMembers)
        {
            throw new ArgumentOutOfRangeException(
                nameof(maxMembers),
                $"Maximum selected members must be between 1 and {MaximumMaxSelectedMembers}.");
        }
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "Snapshot failure transport records Available=false and the real error message; disconnected sessions and cancellation are not reportable and propagate.")]
    internal static PivotSnapshotProperty<T> TryReadSnapshotProperty<T>(Func<T> read)
    {
        try
        {
            return new PivotSnapshotProperty<T>(true, read(), null);
        }
        catch (COMException ex) when (CreatedObjectFailure.CanReport(ex))
        {
            return new PivotSnapshotProperty<T>(false, default, ex.Message);
        }
        catch (NotSupportedException ex)
        {
            return new PivotSnapshotProperty<T>(false, default, ex.Message);
        }
    }
}

internal readonly record struct PivotSnapshotProperty<T>(
    bool Available,
    T? Value,
    string? ErrorMessage);
