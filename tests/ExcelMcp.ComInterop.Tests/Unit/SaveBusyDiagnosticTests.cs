using System.Runtime.InteropServices;
using Microsoft.Extensions.Logging.Abstractions;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Xunit;

namespace Sbroenne.ExcelMcp.ComInterop.Tests.Unit;

[Trait("Layer", "ComInterop")]
[Trait("Category", "Unit")]
[Trait("Feature", "SessionLifecycle")]
[Trait("RequiresExcel", "false")]
[Trait("Speed", "Fast")]
public sealed class SaveBusyDiagnosticTests
{
    [Fact]
    public void QueuedSave_CancellationDoesNotTurnIntoFolderBusy()
    {
        var folder = Directory.CreateTempSubdirectory("ExcelMcpSave-");
        try
        {
            using var holder = WorkbookSaveLease.Acquire(Path.Join(folder.FullName, "first.xlsx"));
            Assert.NotNull(holder);
            using var cancellation = new CancellationTokenSource();
            Exception? failure = null;
            var waiter = new Thread(() =>
            {
                cancellation.CancelAfter(TimeSpan.FromMilliseconds(100));
                failure = Record.Exception(() =>
                {
                    using var next = WorkbookSaveLease.Acquire(Path.Join(folder.FullName, "second.xlsx"), cancellation.Token);
                });
            });
            waiter.IsBackground = true;
            waiter.SetApartmentState(ApartmentState.STA);
            waiter.Start();
            Assert.True(waiter.Join(TimeSpan.FromSeconds(15)));
            Assert.Equal(cancellation.Token, Assert.IsType<OperationCanceledException>(failure).CancellationToken);
        }
        finally
        {
            folder.Delete();
        }
    }

    [Theory]
    [InlineData(true, true)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(false, false)]
    [InlineData(null, true)]
    public void SaveFailure_PreservesTheObservationWithoutRetrying(bool? reported, bool saveCallFails)
    {
        Action<bool>? afterSave = null;
        var nativeFailure = Assert.IsType<COMException>(Marshal.GetExceptionForHR(unchecked((int)0x800AC472)));
        int saveAttempts = 0;
        int readAttempts = 0;

        var failure = Assert.Throws<WorkbookSaveIncompleteException>(() => ExcelShutdownService.SaveAndObserve(
            handler => afterSave = handler,
            () => afterSave = null,
            () =>
            {
                saveAttempts++;
                if (reported.HasValue)
                    afterSave!(reported.Value);
                if (saveCallFails)
                    throw nativeFailure;
            },
            () =>
            {
                readAttempts++;
                throw nativeFailure;
            }, "fixture.xlsx", NullLogger.Instance));

        Assert.Same(nativeFailure, failure.InnerException);
        Assert.Equal(reported, failure.ExcelReportedSaveSucceeded);
        Assert.Null(failure.HasUnsavedChanges);
        Assert.Equal(1, saveAttempts);
        Assert.Equal(saveCallFails ? 0 : 1, readAttempts);
        Assert.Null(afterSave);
    }

    [Theory]
    [InlineData(unchecked((int)0x800AC472), false)]
    [InlineData(unchecked((int)0x800AC472), true)]
    [InlineData(unchecked((int)0x800A03EC), false)]
    [InlineData(unchecked((int)0x800A03EC), true)]
    [InlineData(unchecked((int)0x800AC472), false, false)]
    [InlineData(unchecked((int)0x800A03EC), false, false)]
    public void SaveReturned_UnobservedReadFailurePreservesUnconfirmedWrite(int hresult, bool attachFails, bool observeSave = true)
    {
        var readFailure = Assert.IsType<COMException>(Marshal.GetExceptionForHR(hresult));
        int saveAttempts = 0;
        int readAttempts = 0;
        int detachAttempts = 0;

        var failure = Assert.Throws<WorkbookSaveIncompleteException>(() => ExcelShutdownService.SaveAndObserve(
            _ =>
            {
                if (attachFails)
                    throw new NotSupportedException("AfterSave unavailable.");
            },
            () => detachAttempts++,
            () => saveAttempts++,
            () =>
            {
                readAttempts++;
                throw readFailure;
            }, "fixture.xlsx", NullLogger.Instance, observeSave));

        Assert.Same(readFailure, failure.InnerException);
        Assert.Null(failure.ExcelReportedSaveSucceeded);
        Assert.Null(failure.HasUnsavedChanges);
        Assert.Equal(1, saveAttempts);
        Assert.Equal(1, readAttempts);
        Assert.Equal(observeSave && !attachFails ? 1 : 0, detachAttempts);
        if (attachFails)
            Assert.Contains("attach", failure.ObservationError, StringComparison.Ordinal);
        else
            Assert.Null(failure.ObservationError);
    }

    [Fact]
    public void SaveFailure_WithNoEventSinkPreservesBothDiagnostics()
    {
        var native = new InvalidComObjectException("Lost native response.");
        var failure = Assert.Throws<WorkbookSaveIncompleteException>(() => ExcelShutdownService.SaveAndObserve(
            _ => throw new NotSupportedException(), () => throw new InvalidOperationException(),
            () => throw native, () => throw new InvalidOperationException(), "fixture.xlsx", NullLogger.Instance));

        Assert.Same(native, failure.InnerException);
        Assert.Null(failure.ExcelReportedSaveSucceeded);
        Assert.Null(failure.HasUnsavedChanges);
        Assert.Contains("attach", failure.ObservationError, StringComparison.Ordinal);
    }

    [Fact]
    public void FailureBeforeDispatch_PreservesNativeErrorAndNeverWrites()
    {
        var nativeFailure = Assert.IsType<COMException>(Marshal.GetExceptionForHR(unchecked((int)0x800AC472)));

        var failure = Assert.Throws<COMException>(() => ExcelShutdownService.SaveAndObserve(
            _ => { }, () => { }, () => throw new InvalidOperationException("Save must not run."),
            () => throw new InvalidOperationException("Saved must not be read before dispatch."),
            "fixture.xlsx", NullLogger.Instance, beforeSave: () => throw nativeFailure));

        Assert.Same(nativeFailure, failure);
    }

    [Fact]
    public void FinalSaveBusy_PreservesTypedRefusalAndInnerComHResult()
    {
        var comFailure = Assert.IsType<COMException>(Marshal.GetExceptionForHR(unchecked((int)0x800AC472)));
        var failure = ExcelShutdownService.CreateSaveFailureException(comFailure, "fixture.xlsx");

        var busy = Assert.IsType<ExcelBusyException>(failure);
        Assert.Same(comFailure, busy.InnerException);
        Assert.Equal(unchecked((int)0x800AC472), Assert.IsType<COMException>(busy.InnerException).HResult);
        Assert.Contains("not been saved", busy.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(unchecked((int)0x800A03EC))]
    [InlineData(ResiliencePipelines.RPC_E_DISCONNECTED)]
    public void OtherSaveFailures_RetainTheirExistingCategoryAndComCause(int hresult)
    {
        var comFailure = Assert.IsType<COMException>(Marshal.GetExceptionForHR(hresult));
        var failure = ExcelShutdownService.CreateSaveFailureException(comFailure, "fixture.xlsx");

        Assert.IsType<InvalidOperationException>(failure);
        Assert.Same(comFailure, failure.InnerException);
        if (hresult == unchecked((int)0x800A03EC))
        {
            Assert.Contains("before requesting a save", failure.Message, StringComparison.Ordinal);
            Assert.DoesNotContain("locked", failure.Message, StringComparison.OrdinalIgnoreCase);
        }
    }

    [Fact]
    public void SaveBusy_DoesNotInventAnExternalLock_AndExplainsUnsavedState()
    {
        var message = ExcelShutdownService.CreateSaveFailureMessage(
            unchecked((int)0x800AC472), "fixture.xlsx", "Excel declined automation.");

        Assert.Contains("Excel is busy", message, StringComparison.Ordinal);
        Assert.Contains("not been saved", message, StringComparison.Ordinal);
        Assert.Contains("open workbook", message, StringComparison.Ordinal);
        Assert.DoesNotContain("another user", message, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("dialog", message, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("locked", message, StringComparison.OrdinalIgnoreCase);
    }
}
