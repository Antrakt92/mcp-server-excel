using Sbroenne.ExcelMcp.ComInterop.Session;
using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

[Trait("Category", "Unit")]
[Trait("RequiresExcel", "false")]
public sealed class PersistentServiceCleanupFailureTests
{
    [Theory]
    [InlineData("session.create", "session.create", nameof(SessionRetainedException), "owned", "owned")]
    [InlineData("session.open", "session.open", nameof(SessionRetainedException), "owned", "owned")]
    [InlineData("session.create", "session.open", nameof(SessionRetainedException), "other", null)]
    [InlineData("session.open", "session.open", nameof(SessionStartupPendingException), "pending", null)]
    [InlineData("session.create", "session.create", nameof(SessionRetainedException), " ", null)]
    [InlineData("session.create", "session.create", nameof(SessionRetainedException), null, null)]
    public void StartupFailure_RetainsOnlyMatchingCleanupIdAndPreservesBothErrors(
        string command, string responseCommand, string exceptionType, string? id, string? expectedId)
    {
        using var manager = new SessionManager();
        var response = new ServiceResponse
        {
            Success = false,
            Command = responseCommand,
            SessionId = id,
            ExceptionType = exceptionType,
            ErrorMessage = "Startup failed",
            InnerError = "Close failed",
            HResult = "0x800706BE"
        };

        var error = PersistentServiceWorkbookFixture.CreateStartupException(command, response, manager, out var cleanupId);

        Assert.Equal(expectedId, cleanupId);
        Assert.Contains("Startup failed", error.Message);
        Assert.Contains("Close failed", error.Message);
        if (expectedId is not null)
        {
            Assert.Contains(expectedId, error.Message);
            Assert.Contains("0x800706BE", error.Message);
            Assert.Contains("process=unknown", error.Message);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ThrowIfFailed_PreservesOriginalFailureLocation(bool cleanupAlsoFails)
    {
        var primary = Assert.Throws<InvalidOperationException>(ThrowPrimaryFailure);
        var failure = cleanupAlsoFails
            ? PersistentServiceCleanupFailures.Combine(
                primary, Assert.Throws<IOException>(ThrowCleanupFailure))
            : primary;

        var reported = Record.Exception(() => PersistentServiceCleanupFailures.ThrowIfFailed(failure));

        Assert.Same(failure, reported);
        Assert.Contains(nameof(ThrowPrimaryFailure), primary.StackTrace);
        if (cleanupAlsoFails)
        {
            var failures = Assert.IsType<AggregateException>(reported).Flatten().InnerExceptions;
            Assert.Equal(2, failures.Count);
            Assert.Same(primary, failures[0]);
            Assert.Contains(nameof(ThrowPrimaryFailure), failures[0].StackTrace);
            Assert.Contains(nameof(ThrowCleanupFailure), failures[1].StackTrace);
        }
    }

    [Fact]
    public void ThrowIfFailed_NoFailureCompletesNormally()
    {
        PersistentServiceCleanupFailures.ThrowIfFailed(null);
    }

    [System.Runtime.CompilerServices.MethodImpl(
        System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
    private static void ThrowPrimaryFailure() => throw new InvalidOperationException("test");

    [System.Runtime.CompilerServices.MethodImpl(
        System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
    private static void ThrowCleanupFailure() => throw new IOException("cleanup");

    [Fact]
    public void Run_PreservesPrimaryAndEveryCleanupFailureAndContinuesCleanup()
    {
        var primary = new InvalidOperationException("test");
        var first = new IOException("first cleanup");
        var second = new UnauthorizedAccessException("second cleanup");
        bool completed = false;

        var error = Assert.Throws<AggregateException>(() => PersistentServiceCleanupFailures.Run(
            () => throw primary,
            () => throw first,
            () => throw second,
            () => completed = true));

        var failures = error.Flatten().InnerExceptions;
        Assert.Equal(3, failures.Count);
        Assert.Contains(primary, failures);
        Assert.Contains(first, failures);
        Assert.Contains(second, failures);
        Assert.True(completed);
    }

    [Fact]
    public void Run_CleanupFailureCannotTurnPassingTestIntoSuccess()
    {
        var failure = new IOException("cleanup");
        var error = Assert.Throws<IOException>(() => PersistentServiceCleanupFailures.Run(
            () => { },
            () => throw failure));
        Assert.Same(failure, error);
    }

    [Fact]
    public void Run_PassingTestAndCleanupCompleteNormally()
    {
        var order = new List<string>();
        PersistentServiceCleanupFailures.Run(
            () => order.Add("test"),
            () => order.Add("first"),
            () => order.Add("second"));
        Assert.Equal(["test", "first", "second"], order);
    }

    [Fact]
    public void Combine_PreservesEveryCleanupFailure()
    {
        var closeFailure = new InvalidOperationException("close");
        var disposeFailure = new IOException("dispose");
        var directoryFailure = new UnauthorizedAccessException("directory");

        Exception? combined = null;
        combined = PersistentServiceCleanupFailures.Combine(
            combined,
            closeFailure);
        combined = PersistentServiceCleanupFailures.Combine(
            combined,
            disposeFailure);
        combined = PersistentServiceCleanupFailures.Combine(
            combined,
            directoryFailure);

        var aggregate = Assert.IsType<AggregateException>(combined);
        var failures = aggregate.Flatten().InnerExceptions;
        Assert.Equal(3, failures.Count);
        Assert.Contains(closeFailure, failures);
        Assert.Contains(disposeFailure, failures);
        Assert.Contains(directoryFailure, failures);
    }
}
