using System.Runtime.InteropServices;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Tests.Helpers;
using Sbroenne.ExcelMcp.Core.Utilities;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Category", "Unit")]
[Trait("Feature", "SessionLifecycle")]
[Trait("Layer", "Core")]
[Trait("RequiresExcel", "false")]
[Trait("Speed", "Fast")]
public sealed class WorkbookSaveDispatchTests
{
    [Theory]
    [InlineData(unchecked((int)0x800A03EC), "ComInterop")]
    [InlineData(unchecked((int)0x800AC472), "Busy")]
    public void LostSaveReply_DoesNotRepeatTheWrite(int hresult, string category)
    {
        var native = Assert.IsType<COMException>(Marshal.GetExceptionForHR(hresult));
        var writes = 0;
        var workbook = CreateWorkbook(() => true, () =>
        {
            // Excel has already run the workbook handler. A repeat would appear to succeed.
            if (++writes == 1)
                throw native;
        });

        var failure = Record.Exception(() => ExcelShutdownService.SaveWorkbookWithTimeout(workbook, "fixture.xlsx"));

        Assert.Equal(1, writes);
        var incomplete = Assert.IsType<WorkbookSaveIncompleteException>(failure);
        Assert.Same(native, incomplete.InnerException);
        Assert.Null(incomplete.ExcelReportedSaveSucceeded);
        Assert.Null(incomplete.HasUnsavedChanges);
        Assert.Equal(category, OperationFailureClassifier.Classify(incomplete));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Save_ChangedLocationWithSuccessfulEvent_DoesNotConfirmOriginalTarget(bool dirty)
    {
        var name = "target.xlsx";
        var workbook = CreateWorkbook(() => true, () => name = "elsewhere.xlsx",
            () => Path.Join(AppContext.BaseDirectory, name), () => !dirty);

        var failure = Assert.Throws<WorkbookSaveIncompleteException>(() =>
            ExcelShutdownService.SaveWorkbookWithTimeout(workbook, name, null, default, observeSave: true));

        Assert.Contains("path changed", failure.Message, StringComparison.OrdinalIgnoreCase);
        Assert.True(failure.ExcelReportedSaveSucceeded);
        Assert.Equal(dirty, failure.HasUnsavedChanges);
        Assert.True(failure.PathChanged);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Save_PathReadbackFailsAfterWrite_PreservesTheReplyWithoutRetry(bool dirty)
    {
        int writes = 0;
        var native = Assert.IsType<COMException>(Marshal.GetExceptionForHR(unchecked((int)0x800AC472)));
        var workbook = CreateWorkbook(() => true, () => writes++,
            () => writes == 0 ? Path.Join(AppContext.BaseDirectory, "target.xlsx") : throw native, () => !dirty);

        var error = Assert.Throws<WorkbookSaveIncompleteException>(() =>
            ExcelShutdownService.SaveWorkbookWithTimeout(workbook, "target.xlsx", null, default, observeSave: true));

        Assert.Equal(1, writes);
        Assert.True(error.ExcelReportedSaveSucceeded);
        Assert.Equal(dirty, error.HasUnsavedChanges);
        Assert.Same(native, error.InnerException);
        Assert.Equal("Busy", OperationFailureClassifier.Classify(error));
    }

    [Fact]
    public void TransientReadinessFailure_RetriesBeforeTheOnlyWrite()
    {
        var transient = Assert.IsType<COMException>(Marshal.GetExceptionForHR(unchecked((int)0x800A03EC)));
        var probes = 0;
        var writes = 0;
        var workbook = CreateWorkbook(() => ++probes < 3 ? throw transient : true, () => writes++);

        ExcelShutdownService.SaveWorkbookWithTimeout(workbook, "fixture.xlsx");

        Assert.Equal(3, probes);
        Assert.Equal(1, writes);
    }

    [Fact]
    public void ReadinessNeverConfirmed_StopsAfterThreeChecksWithoutSaving()
    {
        var native = Assert.IsType<COMException>(Marshal.GetExceptionForHR(unchecked((int)0x800AC472)));
        var probes = 0;
        var writes = 0;
        var workbook = CreateWorkbook(() =>
        {
            probes++;
            throw native;
        }, () => writes++);

        var refusal = Assert.Throws<ExcelBusyException>(() =>
            ExcelShutdownService.SaveWorkbookWithTimeout(workbook, "fixture.xlsx"));

        Assert.Same(native, refusal.InnerException);
        Assert.Equal(3, probes);
        Assert.Equal(0, writes);
    }

    [Fact]
    public void CancellationDuringPreflight_StopsBeforeWriting()
    {
        using var cancellation = new CancellationTokenSource();
        var writes = 0;
        var workbook = CreateWorkbook(() =>
        {
            cancellation.Cancel();
            return true;
        }, () => writes++);

        var failure = Record.Exception(() =>
            ExcelShutdownService.SaveWorkbookWithTimeout(workbook, cancellationToken: cancellation.Token));

        Assert.Equal(0, writes);
        Assert.Equal(cancellation.Token, Assert.IsType<OperationCanceledException>(failure).CancellationToken);
    }

    [Fact]
    public void PathChangesDuringReadinessCheck_DoesNotSaveToTheNewName()
    {
        var path = "original.xlsx";
        var writes = 0;
        var workbook = CreateWorkbook(() =>
        {
            path = "renamed.xlsx";
            return true;
        }, () => writes++, () => Path.Join(AppContext.BaseDirectory, path));

        var error = Assert.Throws<InvalidOperationException>(() => ExcelShutdownService.SaveWorkbookWithTimeout(workbook));

        Assert.Contains("path changed", error.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(0, writes);
    }

    [Fact]
    public void TraySelection_OnlyAcceptsTheCloudLocationReportedForTheLocalFile()
    {
        var local = Path.Join(AppContext.BaseDirectory, "book.xlsx");
        const string original = "https://example.sharepoint.com/first/book.xlsx";
        var reported = original;
        var book = CreateWorkbook(() => true, () => { }, () => reported);
        var selected = new SessionDescriptor("selected", local);
        var locations = new SyncedWorkbookLocations();
        Assert.Throws<InvalidOperationException>(() => ExcelBatch.VerifySelectedLocation(book, selected));
        locations.Record(local, original);
        Assert.Equal(original, locations.RegisteredLocation(local));
        Assert.Equal(original, ExcelBatch.VerifySelectedLocation(book, locations.ForSelection(selected)!));
        reported = "https://example.sharepoint.com/other/book.xlsx";
        Assert.Throws<InvalidOperationException>(() => ExcelBatch.VerifySelectedLocation(book, locations.ForSelection(selected)!));
        Assert.False(ExcelBatch.MatchesLocation(locations.RegisteredLocation(local), reported));
        locations.Forget(local);
        Assert.Same(selected, locations.ForSelection(selected));
        Assert.Equal(local, locations.RegisteredLocation(local));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void EditWhileWaitingToClose_ChecksLateSaveAndPathBeforeClose(bool lostReply)
    {
        var reads = 0;
        var writes = 0;
        var closes = 0;
        var dirty = false;
        var name = "late.xlsx";
        var native = Assert.IsType<COMException>(Marshal.GetExceptionForHR(unchecked((int)0x800A03EC)));
        var workbook = CreateWorkbook(() => true, () =>
        {
            writes++;
            if (lostReply)
                throw native;
            dirty = false;
            name = "renamed-by-event.xlsx";
        }, () =>
        {
            // Excel has been edited by the time the path is rechecked after waiting.
            if (++reads == 2)
                dirty = true;
            return Path.Join(AppContext.BaseDirectory, name);
        }, () => !dirty, () => closes++);

        var error = Record.Exception(() => ExcelShutdownService.CloseWorkbookAndConfirm(
            workbook, workbook.Application, true, "late.xlsx", Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance));

        Assert.Equal(0, closes);
        Assert.Equal(1, writes);
        if (lostReply)
            Assert.Same(native, Assert.IsType<WorkbookSaveIncompleteException>(error).InnerException);
        else
        {
            var mismatch = Assert.IsType<WorkbookSaveIncompleteException>(error);
            Assert.True(mismatch.PathChanged);
            Assert.Contains("path changed after saving", mismatch.Message, StringComparison.OrdinalIgnoreCase);
        }
    }

    private static Excel.Workbook CreateWorkbook(Func<bool> ready, Action save, Func<string>? fullName = null,
        Func<bool>? saved = null, Action? close = null)
    {
        var owner = typeof(ExcelShutdownService).Assembly;
        var application = ExcelInterfaceProxy.Create<Excel.Application>((method, _) => method.Name switch
        {
            "get_Ready" => ready(),
            "get_EnableEvents" => true,
            "get_CalculationState" => Enum.ToObject(method.ReturnType, (int)Excel.XlCalculationState.xlDone),
            _ => throw new NotSupportedException(method.Name)
        }, owner);
        var sheets = ExcelInterfaceProxy.Create<Excel.Sheets>((method, _) =>
            method.Name == "get_Count" ? 0 : throw new NotSupportedException(method.Name), owner);
        var connections = ExcelInterfaceProxy.Create<Excel.Connections>((method, _) =>
            method.Name == "get_Count" ? 0 : throw new NotSupportedException(method.Name), owner);
        var windows = ExcelInterfaceProxy.Create<Excel.Windows>((method, _) =>
            method.Name == "get_Count" ? 1 : throw new NotSupportedException(method.Name), owner);
        Delegate? afterSave = null;
        return ExcelInterfaceProxy.Create<Excel.Workbook>((method, args) =>
        {
            if (method.Name == "add_AfterSave")
            {
                afterSave = Assert.IsAssignableFrom<Delegate>(args![0]);
                return null;
            }
            if (method.Name == "remove_AfterSave")
            {
                Assert.Same(afterSave, args![0]);
                afterSave = null;
                return null;
            }
            if (method.Name == "Save")
            {
                save();
                afterSave?.DynamicInvoke(true);
                return null;
            }
            if (method.Name == "Close" && close is not null)
            {
                close();
                return null;
            }
            return method.Name switch
            {
                "get_Windows" => windows,
                "get_FullName" => fullName?.Invoke() ?? Path.Join(AppContext.BaseDirectory, "fixture.xlsx"),
                "get_ReadOnly" => false,
                "get_Application" => application,
                "get_Connections" => connections,
                "get_Worksheets" => sheets,
                "get_Saved" => saved?.Invoke() ?? true,
                _ => throw new NotSupportedException(method.Name)
            };
        }, owner);
    }
}
