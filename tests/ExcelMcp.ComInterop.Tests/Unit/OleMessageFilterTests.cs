using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using Xunit;

namespace Sbroenne.ExcelMcp.ComInterop.Tests.Unit;

/// <summary>
/// Unit tests for OleMessageFilter registration and revocation.
/// Tests verify that the message filter can be registered/revoked without errors.
///
/// NOTE: These tests verify the registration mechanism but don't test actual
/// COM retry behavior (that requires Excel and would be OnDemand tests).
/// </summary>
[Trait("Category", "Unit")]
[Trait("Speed", "Fast")]
[Trait("Layer", "ComInterop")]
[Trait("RequiresExcel", "false")]
public class OleMessageFilterTests
{
    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    public void RetryRejectedCall_CancelledPendingCall_DoesNotRetry(int rejection)
    {
        using var cancellation = new CancellationTokenSource();
        IOleMessageFilter filter = new OleMessageFilter();
        OleMessageFilter.SetPendingCancellationToken(cancellation.Token);
        try
        {
            cancellation.Cancel();
            Assert.Equal(-1, filter.RetryRejectedCall(nint.Zero, 0, rejection));
        }
        finally
        {
            OleMessageFilter.ClearPendingCancellationToken();
        }
    }

    [Theory]
    [InlineData(2, 0, 100)]
    [InlineData(2, 999, 100)]
    [InlineData(2, 1000, 200)]
    [InlineData(2, 4999, 200)]
    [InlineData(2, 5000, 500)]
    [InlineData(2, 14999, 500)]
    [InlineData(2, 15000, 1000)]
    [InlineData(2, 29999, 1000)]
    [InlineData(2, 30000, -1)]
    [InlineData(2, 30001, -1)]
    [InlineData(2, int.MaxValue, -1)]
    [InlineData(1, 0, 1000)]
    [InlineData(1, 119999, 1000)]
    [InlineData(1, 120000, -1)]
    [InlineData(1, 120001, -1)]
    [InlineData(1, int.MaxValue, -1)]
    [InlineData(0, 0, -1)]
    [InlineData(3, 0, -1)]
    public void RetryRejectedCall_RespectsBackoffAndTimeout(int rejection, int elapsedMilliseconds, int expected)
    {
        IOleMessageFilter filter = new OleMessageFilter();

        Assert.Equal(expected, filter.RetryRejectedCall(nint.Zero, elapsedMilliseconds, rejection));
    }

    [Fact]
    public void Register_PassesTheIMessageFilterVtableToOle()
    {
        nint registeredVtable = 0;
        nint messageFilterVtable = 0;

        RunOnSta(() =>
        {
            OleMessageFilter.RegisterMessageFilterForTests = pointer =>
            {
                if (pointer == 0)
                    return (0, 0); // Restore the empty registration.

                // This local generated COM class has a fixed vtable per interface.
                // Compare tables without calling any filter slot on the supplied pointer.
                var iid = new Guid("00000016-0000-0000-C000-000000000046");
                var result = Marshal.QueryInterface(pointer, in iid, out var filter);
                try
                {
                    Assert.Equal(0, result);
                    Assert.NotEqual(nint.Zero, filter);
                    messageFilterVtable = Marshal.ReadIntPtr(filter);
                    registeredVtable = Marshal.ReadIntPtr(pointer);
                }
                finally
                {
                    if (filter != 0)
                        Marshal.Release(filter);
                }
                return (0, 0);
            };

            OleMessageFilter.Register();
            OleMessageFilter.Revoke();
        });

        Assert.NotEqual(nint.Zero, messageFilterVtable);
        Assert.Equal(messageFilterVtable, registeredVtable);
    }

    [Fact]
    public void RegisterAndRevoke_ReleasesEveryOwnedNativePointer()
    {
        var released = new List<nint>();
        var registrations = new Queue<(int Result, nint Previous)>(
        [
            (0, (nint)22),
            (0, (nint)33)
        ]);

        RunOnSta(() =>
        {
            OleMessageFilter.CreateInterfacePointerForTests = _ => (nint)11;
            OleMessageFilter.RegisterMessageFilterForTests = _ => registrations.Dequeue();
            OleMessageFilter.ReleasePointerForTests = pointer => released.Add(pointer);

            OleMessageFilter.Register();
            OleMessageFilter.Revoke();
        });

        Assert.Equal([(nint)33, (nint)11, (nint)22], released);
    }

    [Fact]
    public void Register_WhenNativeRegistrationFails_ReleasesGeneratedAndReturnedPointers()
    {
        var released = new List<nint>();

        RunOnSta(() =>
        {
            OleMessageFilter.CreateInterfacePointerForTests = _ => (nint)41;
            OleMessageFilter.RegisterMessageFilterForTests = _ => (unchecked((int)0x80004005), (nint)42);
            OleMessageFilter.ReleasePointerForTests = pointer => released.Add(pointer);

            Assert.Throws<InvalidOperationException>(OleMessageFilter.Register);
            Assert.False(OleMessageFilter.IsRegistered);
        });

        Assert.Equal([(nint)42, (nint)41], released);
    }

    [Fact]
    public void Revoke_WhenNativeRestorationFails_PreservesStateForRetry()
    {
        var released = new List<nint>();
        var registrations = new Queue<(int Result, nint Previous)>(
        [
            (0, (nint)62),
            (unchecked((int)0x80004005), (nint)63),
            (0, (nint)64)
        ]);

        RunOnSta(() =>
        {
            OleMessageFilter.CreateInterfacePointerForTests = _ => (nint)61;
            OleMessageFilter.RegisterMessageFilterForTests = _ => registrations.Dequeue();
            OleMessageFilter.ReleasePointerForTests = pointer => released.Add(pointer);

            OleMessageFilter.Register();
            Assert.Throws<InvalidOperationException>(OleMessageFilter.Revoke);
            Assert.True(OleMessageFilter.IsRegistered);
            Assert.Equal([(nint)63], released);

            OleMessageFilter.Revoke();
            Assert.False(OleMessageFilter.IsRegistered);
        });

        Assert.Equal([(nint)63, (nint)64, (nint)61, (nint)62], released);
    }

    [Fact]
    public void Register_OnStaThread_DoesNotThrow() =>
        RunOnSta(() =>
        {
            OleMessageFilter.Register();
            Assert.True(OleMessageFilter.IsRegistered);
            OleMessageFilter.Revoke();
            Assert.False(OleMessageFilter.IsRegistered);
        });

    [Fact]
    public void RegisterAndRevoke_MultipleTimes_DoesNotThrow() =>
        RunOnSta(() =>
        {
            for (int i = 0; i < 2; i++)
            {
                OleMessageFilter.Register();
                Assert.True(OleMessageFilter.IsRegistered);
                OleMessageFilter.Revoke();
                Assert.False(OleMessageFilter.IsRegistered);
            }
        });

    [Fact]
    public void Revoke_WithoutRegister_DoesNotThrow() =>
        RunOnSta(OleMessageFilter.Revoke);

    // Normal calls queue messages to avoid re-entering Excel. During long operations
    // OLE dispatches callbacks through HandleInComingCall, which requests a retry.
    [Fact]
    public void MessagePending_NormalOperation_ReturnsWaitNoProcess() =>
        WithRegisteredFilter(filter => Assert.Equal(1, filter.MessagePending(nint.Zero, 1000, 1)));

    [Fact]
    public void MessagePending_DuringLongOperation_ReturnsWaitDefProcess() =>
        WithRegisteredFilter(filter =>
        {
            OleMessageFilter.EnterLongOperation();
            try
            {
                Assert.Equal(2, filter.MessagePending(nint.Zero, 1000, 1));
            }
            finally
            {
                OleMessageFilter.ExitLongOperation();
            }
        });

    // A rejected call during an enterprise sign-in prompt gets a longer retry window.
    [Fact]
    public void RetryRejectedCall_ServerCallRejected_BelowTimeout_RetriesInsteadOfCancelling() =>
        WithRegisteredFilter(filter => Assert.Equal(1000, filter.RetryRejectedCall(nint.Zero, 5000, 1)));

    [Fact]
    public void RetryRejectedCall_ServerCallRejected_AboveTimeout_Cancels() =>
        WithRegisteredFilter(filter => Assert.Equal(-1, filter.RetryRejectedCall(nint.Zero, 130000, 1)));

    [Fact]
    public void RetryRejectedCall_ServerCallRetryLater_StillRetriesWithBackoff() =>
        WithRegisteredFilter(filter => Assert.Equal(100, filter.RetryRejectedCall(nint.Zero, 500, 2)));

    private static void WithRegisteredFilter(Action<IOleMessageFilter> verify) =>
        RunOnSta(() =>
        {
            OleMessageFilter.Register();
            Assert.True(OleMessageFilter.IsRegistered);
            verify(new OleMessageFilter());
        });

    private static void RunOnSta(Action test)
    {
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                failure = Record.Exception(test);
                // The registration and hooks belong to this STA. Keep both errors if cleanup fails.
                if (OleMessageFilter.IsRegistered && Record.Exception(OleMessageFilter.Revoke) is { } cleanup)
                    failure = failure is null ? cleanup : new AggregateException(failure, cleanup);
            }
            finally
            {
                OleMessageFilter.ResetNativeHooksForTests();
            }
        });

        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        if (failure is not null)
            ExceptionDispatchInfo.Capture(failure).Throw();
    }
}
