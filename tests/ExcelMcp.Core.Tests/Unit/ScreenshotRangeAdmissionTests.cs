using System.Runtime.InteropServices;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Commands.Screenshot;
using Sbroenne.ExcelMcp.Core.Tests.Helpers;
using Sbroenne.ExcelMcp.Core.Utilities;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("Feature", "Screenshot")]
[Trait("RequiresExcel", "false")]
public sealed class ScreenshotRangeAdmissionTests
{
    [Theory]
    [InlineData("A1:B2,Z25:AA26")]
    [InlineData("CombinedSelection")]
    public void CaptureRange_RejectsResolvedMultiAreaSelectionBeforeRendering(string address)
    {
        var areas = ExcelInterfaceProxy.Create<Excel.Areas>((method, _) => method.Name == "get_Count"
            ? 2 : throw new NotSupportedException(method.Name));
        var range = ExcelInterfaceProxy.Create<Excel.Range>((method, _) => method.Name == "get_Areas"
            ? areas : throw new NotSupportedException(method.Name));
        using var batch = CreateBatch(range, address, CancellationToken.None);

        var error = Assert.Throws<ArgumentException>(() => new ScreenshotCommands().CaptureRange(batch, rangeAddress: address));

        Assert.Equal("rangeAddress", error.ParamName);
        Assert.Contains("one rectangular range", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void CaptureRange_CancellationDuringRangeResolution_DoesNotChangeExcelView()
    {
        const string address = "A1:Z30";
        using var cancellation = new CancellationTokenSource();
        var areas = ExcelInterfaceProxy.Create<Excel.Areas>((method, _) => method.Name == "get_Count"
            ? 1 : throw new NotSupportedException(method.Name));
        var range = ExcelInterfaceProxy.Create<Excel.Range>((method, _) =>
        {
            if (method.Name == "get_Areas")
                return areas;
            Assert.Equal("get_Address", method.Name);
            cancellation.Cancel();
            return "$A$1:$Z$30";
        });
        using var batch = CreateBatch(range, address, cancellation.Token);

        var error = Assert.Throws<OperationCanceledException>(
            () => new ScreenshotCommands().CaptureRange(batch, rangeAddress: address));
        Assert.Equal(cancellation.Token, error.CancellationToken);
    }

    [Theory]
    [InlineData("get_ActiveSheet")]
    [InlineData("get_Hwnd")]
    [InlineData("get_ActiveSheet", true)]
    [InlineData("get_WindowState", true)]
    public void CaptureRange_WindowGetterFailure_PreservesOriginalComError(string failingGetter, bool otherActive = false)
    {
#pragma warning disable CA2201 // Inject Excel's ambiguous native failure.
        var failure = new COMException("Native getter failed.", otherActive
            ? unchecked((int)0x800AC472) : unchecked((int)0x800A03EC));
#pragma warning restore CA2201
        var window = ExcelInterfaceProxy.Create<Excel.Window>((method, _) => method.Name switch
        {
            var name when name == failingGetter => throw failure,
            "get_Hwnd" => 1,
            "get_ActiveSheet" => new object(),
            _ => throw new NotSupportedException(method.Name)
        });
        var areas = ExcelInterfaceProxy.Create<Excel.Areas>((method, _) => method.Name == "get_Count"
            ? 1 : throw new NotSupportedException(method.Name));
        var range = ExcelInterfaceProxy.Create<Excel.Range>((method, _) => method.Name switch
        {
            "get_Areas" => areas,
            "get_Address" => "$A$1",
            _ => throw new NotSupportedException(method.Name)
        });
        var previous = otherActive
            ? ExcelInterfaceProxy.Create<Excel.Window>((method, _) => method.Name switch
            {
                "get_Hwnd" => 2,
                "get_ActiveSheet" => new object(),
                _ => throw new NotSupportedException(method.Name)
            })
            : null;
        using var batch = CreateBatch(range, "A1", CancellationToken.None, window, previous);

        var error = Assert.Throws<COMException>(() => new ScreenshotCommands().CaptureRange(batch, rangeAddress: "A1"));

        Assert.Same(failure, error);
        if (otherActive)
        {
            Assert.Equal("Busy", OperationFailureClassifier.Classify(error));
            Assert.Equal("0x800AC472", OperationFailureClassifier.GetComHResult(error));
        }
    }

    [Fact]
    public void BuildPixelOffsets_CancellationDuringFrozenPaneMeasurement_StopsBeforeNextCell()
    {
        using var cancellation = new CancellationTokenSource();
        int rowsRead = 0;
        var item = ExcelInterfaceProxy.Create<Excel.Range>((method, _) =>
        {
            Assert.Equal("get_Height", method.Name);
            cancellation.Cancel();
            return 0d;
        });
        var items = ExcelInterfaceProxy.Create<Excel.Range>((method, _) =>
        {
            Assert.True(method.Name is "get_Item" or "get__Default", method.Name);
            rowsRead++;
            return item;
        });
        var range = ExcelInterfaceProxy.Create<Excel.Range>((method, _) =>
            method.Name == "get_Rows" ? items : throw new NotSupportedException(method.Name));

        var error = Assert.Throws<OperationCanceledException>(() =>
            ScreenshotCommands.BuildPixelOffsets(range, true, [new CapturePlanner.Segment(1, 3, 0, 0)],
                1, int.MaxValue, cancellation.Token));
        Assert.Equal(cancellation.Token, error.CancellationToken);
        Assert.Equal(1, rowsRead);
    }

    private static IExcelBatch CreateBatch(Excel.Range range, string address, CancellationToken operationToken,
        Excel.Window? window = null, Excel.Window? activeWindow = null)
    {
        var sheet = ExcelInterfaceProxy.Create<Excel.Worksheet>((method, args) =>
        {
            if (window is not null && method.Name == "get_Visible")
                return Enum.ToObject(method.ReturnType, (int)Excel.XlSheetVisibility.xlSheetVisible);
            if (method.Name == "get_Name")
                return "Sheet1";
            Assert.Equal("get_Range", method.Name);
            Assert.Equal(address, args![0]);
            return range;
        });
        var workbook = ExcelInterfaceProxy.Create<Excel.Workbook>((method, _) => method.Name switch
        {
            "get_ActiveSheet" => sheet,
            "get_Windows" when window is not null => ExcelInterfaceProxy.Create<Excel.Windows>((item, _) =>
                item.Name is "get_Item" or "get__Default" ? window : throw new NotSupportedException(item.Name)),
            _ => throw new NotSupportedException(method.Name)
        });
        var app = ExcelInterfaceProxy.Create<Excel.Application>((method, _) => method.Name switch
        {
            "get_Visible" or "get_ScreenUpdating" when window is not null => true,
            "get_ActiveWindow" when window is not null => activeWindow ?? window,
            "get_ActiveWorkbook" when window is not null => workbook,
            _ => throw new NotSupportedException(method.Name)
        });
        var context = ExcelInterfaceProxy.CreateContext(app, workbook, "fixture.xlsx");
        return ExcelInterfaceProxy.Create<IExcelBatch>((method, args) => method.Name switch
        {
            nameof(IDisposable.Dispose) => null,
            nameof(IExcelBatch.Execute) => Assert.IsType<Func<ExcelContext, CancellationToken, ScreenshotResult>>(
                args![0])(context, operationToken),
            _ => throw new NotSupportedException(method.Name)
        });
    }
}
