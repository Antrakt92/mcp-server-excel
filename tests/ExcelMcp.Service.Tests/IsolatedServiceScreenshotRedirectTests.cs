using System.Text.Json;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Service.Tests;

[Collection("ServiceWorkflow")]
[Trait("Category", "Integration")]
[Trait("Layer", "Service")]
[Trait("RequiresExcel", "true")]
[Trait("Feature", "Screenshot")]
public sealed class IsolatedServiceScreenshotRedirectTests : WorksheetRedirectTestBase
{
    private static readonly Color TargetColor = Color.FromArgb(29, 167, 196);
    private static readonly Color NeighborColor = Color.FromArgb(209, 29, 157);

    [Theory]
    [InlineData("screenshot.capture", false)]
    [InlineData("screenshot.capture-sheet", false)]
    [InlineData("screenshot.capture", true)]
    [InlineData("screenshot.capture-sheet", true)]
    public Task Capture_WorksheetActivateRedirect_RejectsImage(string command, bool duringRestore)
    {
        var arguments = CaptureArguments(command);
        return duringRestore
            ? AssertRestoreRedirectAsync(command, arguments)
            : AssertRedirectAsync(command, arguments, onSelection: false);
    }

    [Theory]
    [InlineData("screenshot.capture", "normal")]
    [InlineData("screenshot.capture-sheet", "maximized")]
    public async Task Capture_MinimizedWindow_PreservesStateForNextRestore(string command, string state)
    {
        await Fixture.SendAsync("window.show", new { });
        await Fixture.SendAsync("sheet.create", new { sheetName = Destination });
        Fixture.ExecuteRawVerification((context, _) =>
        {
            Excel.Worksheet? sheet = null;
            try
            {
                sheet = ComUtilities.FindSheet(context.Book, Destination);
                Assert.NotNull(sheet);
                FillMarker(sheet, TargetColor);
            }
            finally
            {
                ComUtilities.Release(ref sheet);
            }
        });
        await Fixture.SendAsync("window.set-state", new { windowState = state });
        await AssertState(state);
        await Fixture.SendAsync("window.set-state", new { windowState = "minimized" });
        await AssertState("minimized");

        var response = await Fixture.SendAsync(command, CaptureArguments(command));

        using var result = JsonDocument.Parse(response.Result!);
        AssertTargetImage(result.RootElement);
        await AssertState("minimized");
        await Fixture.SendAsync("window.show", new { });
        await AssertState(state);

        async Task AssertState(string expected)
        {
            var info = await Fixture.SendAsync("window.get-info", new { });
            using var json = JsonDocument.Parse(info.Result!);
            Assert.Equal(expected, json.RootElement.GetProperty("windowState").GetString());
        }
    }

    [Fact]
    public async Task Capture_TwoWindowsOfOneWorkbook_RestoresSelectionsAndFocus()
    {
        await Fixture.SendAsync("window.show", new { });
        await Fixture.SendAsync("sheet.create", new { sheetName = Destination });
        await Fixture.SendAsync("sheet.create", new { sheetName = Origin });
        await Fixture.SendAsync("window.set-view", new { sheetName = Origin, topLeftCell = "A1", select = "E12" });
        int first = 0, second = 0;
        Fixture.ExecuteRawVerification((context, _) =>
        {
            VerifyTargetView(context.Book, active => first = active.Hwnd);
            Excel.Window? window = null;
            Excel.Worksheet? sheet = null;
            Excel.Range? selection = null;
            try
            {
                sheet = ComUtilities.FindSheet(context.Book, Destination);
                Assert.NotNull(sheet);
                FillMarker(sheet, TargetColor);
                window = context.Book.NewWindow();
                window.Activate();
                second = window.Hwnd;
                Assert.NotEqual(first, second);
                sheet.Activate();
                selection = sheet.Range["D8"];
                selection.Select();
                Assert.Equal(second, ActiveWindowHandle(context, context.Book));
                VerifyTargetView(context.Book, other => Assert.Equal(first, other.Hwnd), index: 2);
            }
            finally
            {
                ComUtilities.Release(ref selection);
                ComUtilities.Release(ref sheet);
                ComUtilities.Release(ref window);
            }
        });

        const string command = "screenshot.capture";
        var response = await Fixture.SendAsync(command, CaptureArguments(command));

        using var result = JsonDocument.Parse(response.Result!);
        AssertTargetImage(result.RootElement);
        Fixture.ExecuteRawVerification((context, _) =>
        {
            Assert.Equal(second, ActiveWindowHandle(context, context.Book));
            VerifyTargetView(context.Book, window => Assert.Equal(first, window.Hwnd), index: 2);
        });
    }

    public enum TargetState { Normal, HiddenSheet, Redirected, Minimized, MinimizedAndRedirected, RedirectOnReturn }

    [Theory]
    [InlineData("screenshot.capture", TargetState.RedirectOnReturn)]
    [InlineData("screenshot.capture-sheet", TargetState.RedirectOnReturn)]
    [InlineData("screenshot.capture", TargetState.Normal)]
    [InlineData("screenshot.capture-sheet", TargetState.Normal)]
    [InlineData("screenshot.capture", TargetState.HiddenSheet)]
    [InlineData("screenshot.capture-sheet", TargetState.HiddenSheet)]
    [InlineData("screenshot.capture", TargetState.Redirected)]
    [InlineData("screenshot.capture-sheet", TargetState.Redirected)]
    [InlineData("screenshot.capture", TargetState.Minimized)]
    [InlineData("screenshot.capture-sheet", TargetState.Minimized)]
    [InlineData("screenshot.capture", TargetState.MinimizedAndRedirected)]
    [InlineData("screenshot.capture-sheet", TargetState.MinimizedAndRedirected)]
    public async Task Capture_PreservesBothWindows_WhenAnotherWorkbookIsActive(string command, TargetState target)
    {
        await Fixture.SendAsync("window.show", new { });
        await Fixture.SendAsync("sheet.create", new { sheetName = Destination });
        await Fixture.SendAsync("sheet.create", new { sheetName = Origin });
        await Fixture.SendAsync("window.set-view", new { sheetName = Origin, topLeftCell = "A1", select = "E12" });
        bool capture = target is TargetState.Normal or TargetState.Minimized;
        bool minimized = target is TargetState.Minimized or TargetState.MinimizedAndRedirected;
        bool redirected = target is TargetState.Redirected or TargetState.MinimizedAndRedirected;
        if (redirected)
            InstallRedirect(onSelection: false);

        Excel.Workbook? neighbor = null;
        var failure = await Record.ExceptionAsync(async () =>
        {
            int previousHandle = Fixture.ExecuteRawVerification((context, _) =>
            {
                context.VerifySoleActiveWorkbook();
                Excel.Worksheet? destination = null;
                Excel.Workbooks? books = null;
                Excel.Worksheet? sheet = null;
                Excel.Range? marker = null;
                try
                {
                    destination = ComUtilities.FindSheet(context.Book, Destination);
                    Assert.NotNull(destination);
                    if (capture)
                        FillMarker(destination, TargetColor);
                    if (target is TargetState.HiddenSheet)
                    {
                        destination.Visible = Excel.XlSheetVisibility.xlSheetHidden;
                        Assert.Equal(Excel.XlSheetVisibility.xlSheetHidden, destination.Visible);
                    }
                    VerifyTargetView(context.Book);
                    int targetHandle = context.App.Hwnd;
                    Assert.NotEqual(0, targetHandle);
                    books = context.App.Workbooks;
                    neighbor = books.Add(Excel.XlWBATemplate.xlWBATWorksheet);
                    neighbor.EnableAutoRecover = false;
                    if (target is TargetState.RedirectOnReturn)
                    {
                        // Returning focus to the neighbor can change the restored tab while
                        // leaving the expected workbook and selection active in the foreground.
                        var bookName = context.Book.Name.Replace("\"", "\"\"", StringComparison.Ordinal);
                        PersistentServiceVbaFixture.AddEventCode(neighbor, $"""
                            Private Sub Workbook_WindowActivate(ByVal Wn As Window)
                                On Error GoTo Done
                                Application.EnableEvents = False
                                With Workbooks("{bookName}")
                                    .Activate
                                    .Worksheets("TK 16").Activate
                                    .Worksheets("TK 16").Range("E5").Value2 = "redirected"
                                End With
                                Wn.Activate
                            Done:
                                Application.EnableEvents = True
                            End Sub
                            """);
                    }
                    sheet = (Excel.Worksheet)neighbor.ActiveSheet;
                    if (capture)
                        FillMarker(sheet, NeighborColor);
                    marker = sheet.Range["D8"];
                    marker.Select();
                    if (minimized)
                        VerifyTargetView(context.Book, window => window.WindowState = Excel.XlWindowState.xlMinimized);
                    int handle = ActiveWindowHandle(context, neighbor);
                    Assert.NotEqual(0, handle);
                    Assert.NotEqual(targetHandle, handle);
                    return handle;
                }
                finally
                {
                    ComUtilities.Release(ref marker);
                    ComUtilities.Release(ref sheet);
                    ComUtilities.Release(ref books);
                    ComUtilities.Release(ref destination);
                }
            });

            if (capture)
            {
                var response = await Fixture.SendAsync(command, CaptureArguments(command));
                using var result = JsonDocument.Parse(response.Result!);
                AssertTargetImage(result.RootElement);
            }
            else
            {
                var refused = await Fixture.SendForFailureAsync(command, CaptureArguments(command));
                Assert.DoesNotContain("imageBase64", refused.Result ?? string.Empty, StringComparison.OrdinalIgnoreCase);
                if (target is TargetState.RedirectOnReturn)
                    Assert.Contains("restor", refused.ErrorMessage, StringComparison.OrdinalIgnoreCase);
                else
                    Assert.Contains(Destination, refused.ErrorMessage, StringComparison.Ordinal);
            }
            Fixture.ExecuteRawVerification((context, _) =>
            {
                Assert.Equal(previousHandle, ActiveWindowHandle(context, neighbor!));
                if (target is TargetState.RedirectOnReturn)
                {
                    AssertRedirectOnReturn(context.Book);
                    return;
                }
                VerifyTargetView(context.Book, window =>
                {
                    if (minimized)
                        Assert.Equal(Excel.XlWindowState.xlMinimized, window.WindowState);
                });
            });
            if (redirected)
            {
                var cells = await Fixture.SendAsync("range.get-values", new { sheetName = Origin, rangeAddress = "A1" });
                using var result = JsonDocument.Parse(cells.Result!);
                Assert.Equal("activated", result.RootElement.GetProperty("values")[0][0].GetString());
            }
        });
        var cleanup = Record.Exception(() => Fixture.ExecuteRawVerification((_, _) =>
        {
            try
            {
                if (neighbor is not null)
                    ExcelShutdownService.CloseTemporaryWorkbook(neighbor);
            }
            finally
            {
                ComUtilities.Release(ref neighbor);
            }
        }));
        PersistentServiceCleanupFailures.ThrowIfFailed(cleanup is null
            ? failure
            : PersistentServiceCleanupFailures.Combine(failure, cleanup));
    }

    private static void FillMarker(Excel.Worksheet sheet, Color color)
    {
        Excel.Range? block = null;
        Excel.Interior? fill = null;
        try
        {
            block = sheet.Range["A1:D6"];
            fill = block.Interior;
            fill.Color = ColorTranslator.ToOle(color);
            Assert.Equal(ColorTranslator.ToOle(color), Convert.ToInt32((object)fill.Color, System.Globalization.CultureInfo.InvariantCulture));
        }
        finally
        {
            ComUtilities.Release(ref fill);
            ComUtilities.Release(ref block);
        }
    }

    private static void AssertTargetImage(JsonElement result)
    {
        Assert.Equal(Destination, result.GetProperty("sheetName").GetString());
        Assert.Equal("image/png", result.GetProperty("mimeType").GetString());
        using var stream = new MemoryStream(result.GetProperty("imageBase64").GetBytesFromBase64());
        using var image = new Bitmap(stream);
        Assert.Equal(image.Width, result.GetProperty("width").GetInt32());
        Assert.Equal(image.Height, result.GetProperty("height").GetInt32());

        // A whole-sheet capture can include more than the marked cells at any DPI.
        int targetPixels = 0, neighborPixels = 0;
        for (int y = 0; y < image.Height; y++)
        {
            for (int x = 0; x < image.Width; x++)
            {
                var pixel = image.GetPixel(x, y).ToArgb();
                if (pixel == TargetColor.ToArgb()) targetPixels++;
                if (pixel == NeighborColor.ToArgb()) neighborPixels++;
            }
        }
        Assert.True(targetPixels >= 64, $"Only {targetPixels} pixels matched the target worksheet.");
        Assert.Equal(0, neighborPixels);
    }

    private static void AssertRedirectOnReturn(Excel.Workbook workbook)
    {
        Excel.Worksheet? active = null;
        Excel.Range? marker = null;
        try
        {
            active = (Excel.Worksheet)workbook.ActiveSheet;
            Assert.Equal(Destination, active.Name);
            marker = active.Range["E5"];
            Assert.Equal("redirected", (object)marker.Value2);
        }
        finally
        {
            ComUtilities.Release(ref marker);
            ComUtilities.Release(ref active);
        }
    }

    private static void VerifyTargetView(Excel.Workbook workbook, Action<Excel.Window>? inspect = null, int index = 1)
    {
        Excel.Windows? windows = null;
        Excel.Window? window = null;
        object? sheet = null;
        Excel.Range? selection = null;
        try
        {
            windows = workbook.Windows;
            window = windows[index];
            inspect?.Invoke(window);
            sheet = window.ActiveSheet;
            Assert.Equal(Origin, ((Excel.Worksheet)sheet).Name);
            selection = window.RangeSelection;
            Assert.Equal("$E$12", selection.Address);
        }
        finally
        {
            ComUtilities.Release(ref selection);
            ComUtilities.Release(ref sheet);
            ComUtilities.Release(ref window);
            ComUtilities.Release(ref windows);
        }
    }

    private static int ActiveWindowHandle(ExcelContext context, Excel.Workbook expected)
    {
        Excel.Workbook? active = null;
        Excel.Window? window = null;
        object? selection = null;
        try
        {
            active = context.App.ActiveWorkbook;
            Assert.Same(expected, active);
            window = context.App.ActiveWindow;
            selection = window.Selection;
            Assert.Equal("$D$8", ((Excel.Range)selection).Address);
            return window.Hwnd;
        }
        finally
        {
            ComUtilities.Release(ref selection);
            ComUtilities.Release(ref window);
            ComUtilities.Release(ref active);
        }
    }

    private static object CaptureArguments(string command) => command == "screenshot.capture"
        ? new { sheetName = Destination, rangeAddress = "A1:B2", quality = "High" }
        : new { sheetName = Destination, quality = "High" };
}
