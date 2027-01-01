using Sbroenne.ExcelMcp.ComInterop;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Service.Tests;

[Collection("ServiceWorkflow")]
[Trait("Category", "Integration")]
[Trait("Layer", "Service")]
[Trait("RequiresExcel", "true")]
[Trait("Feature", "Window")]
public sealed class PersistentServiceWindowRedirectTests : WorksheetRedirectTestBase
{
    [Fact]
    public Task GetView_WorksheetActivateRedirect_RejectsWrongSheet() =>
        AssertRedirectAsync("window.get-view", new { sheetName = Destination }, onSelection: false);

    [Fact]
    public Task SetView_WorksheetActivateRedirect_DoesNotScrollOtherSheet() =>
        AssertRedirectAsync("window.set-view", new { sheetName = Destination, topLeftCell = "A900" }, onSelection: false);

    [Fact]
    public Task SetView_WorksheetSelectionChangeRedirect_DoesNotScrollOtherSheet() =>
        AssertRedirectAsync("window.set-view", new { sheetName = Destination, topLeftCell = "A900", select = "F21" },
            onSelection: true);
}

// Each event handler can change Excel state while a sheet is being activated.
// Discard the whole test workbook instead of deleting its event-bearing sheets.
public abstract class WorksheetRedirectTestBase : IAsyncLifetime, IDisposable
{
    private readonly PersistentServiceVbaFixture _workbook = new();
    protected PersistentServiceVbaFixture Fixture => _workbook;
    protected const string Origin = "Origin";
    protected const string Destination = "TK 16";

    public Task InitializeAsync() => _workbook.InitializeAsync();
    public Task DisposeAsync() => _workbook.DisposeAsync();
    public void Dispose()
    {
        _workbook.Dispose();
        GC.SuppressFinalize(this);
    }

    protected async Task AssertRedirectAsync(string command, object arguments, bool onSelection)
    {
        await _workbook.SendAsync("sheet.create", new { sheetName = Origin });
        await _workbook.SendAsync("sheet.create", new { sheetName = Destination });
        await _workbook.SendAsync("range.set-values", new
        {
            sheetName = Destination,
            rangeAddress = "A1:B2",
            values = new object[][] { ["Target", 16], ["Next", 17] }
        });
        await _workbook.SendAsync("window.set-view", new { sheetName = Destination, topLeftCell = "A1", select = "A1" });
        await _workbook.SendAsync("window.set-zoom", new { sheetName = Origin, zoom = 110 });
        await _workbook.SendAsync("window.set-view", new { sheetName = Origin, topLeftCell = "E20", select = "H30" });
        InstallRedirect(onSelection);
        AssertOriginView(null);

        var failure = await _workbook.SendForFailureAsync(command, arguments);

        Assert.False(failure.Success);
        Assert.Contains(Destination, failure.ErrorMessage, StringComparison.Ordinal);
        Assert.DoesNotContain("imageBase64", failure.Result ?? string.Empty, StringComparison.OrdinalIgnoreCase);
        AssertOriginView(onSelection ? "selected" : "activated");
    }

    protected void InstallRedirect(bool onSelection)
    {
        var source = onSelection ? """
            Private Sub Worksheet_SelectionChange(ByVal Target As Range)
                If Target.Address <> "$F$21" Then Exit Sub
                With ThisWorkbook.Worksheets("Origin")
                    .Range("A1").Value2 = .Range("A1").Value2 & "selected"
                    .Activate
                End With
            End Sub
            """ : """
            Private Sub Worksheet_Activate()
                With ThisWorkbook.Worksheets("Origin")
                    .Range("A1").Value2 = .Range("A1").Value2 & "activated"
                    .Activate
                End With
            End Sub
            """;
        InstallHandler(Destination, source);
    }

    protected async Task AssertRestoreRedirectAsync(string command, object arguments)
    {
        await _workbook.SendAsync("sheet.create", new { sheetName = Destination });
        await _workbook.SendAsync("range.set-values", new
        {
            sheetName = Destination,
            rangeAddress = "A1:B2",
            values = new object[][] { ["Target", 16], ["Next", 17] }
        });
        await _workbook.SendAsync("sheet.create", new { sheetName = Origin });
        await _workbook.SendAsync("window.set-view", new { sheetName = Origin, topLeftCell = "E20" });
        InstallHandler(Origin, """
            Private Sub Worksheet_Activate()
                With ThisWorkbook.Worksheets("TK 16")
                    .Range("D4").Value2 = .Range("D4").Value2 & "restored"
                    .Activate
                End With
            End Sub
            """);

        var failure = await _workbook.SendForFailureAsync(command, arguments);
        Assert.False(failure.Success);
        Assert.Contains("restor", failure.ErrorMessage, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("imageBase64", failure.Result ?? string.Empty, StringComparison.OrdinalIgnoreCase);
        _workbook.ExecuteRawVerification((context, _) =>
        {
            object? active = null;
            Excel.Range? marker = null;
            try
            {
                active = context.App.ActiveSheet;
                var sheet = (Excel.Worksheet)active;
                Assert.Equal(Destination, sheet.Name);
                marker = sheet.Range["D4"];
                Assert.Equal("restored", (object)marker.Value2);
            }
            finally
            {
                ComUtilities.Release(ref marker);
                ComUtilities.Release(ref active);
            }
        });
    }

    private void InstallHandler(string sheetName, string source)
    {
        _workbook.ExecuteRawVerification((context, _) =>
        {
            Excel.Worksheet? sheet = null;
            try
            {
                Assert.True(context.App.EnableEvents);
                sheet = ComUtilities.FindSheet(context.Book, sheetName);
                Assert.NotNull(sheet);
                PersistentServiceVbaFixture.AddEventCode(context.Book, source, sheet);
            }
            finally
            {
                ComUtilities.Release(ref sheet);
            }
        });
    }

    private void AssertOriginView(string? expectedMarker) =>
        _workbook.ExecuteRawVerification((context, _) =>
        {
            Excel.Window? window = null;
            object? activeSheet = null;
            object? selection = null;
            Excel.Range? marker = null;
            try
            {
                window = context.App.ActiveWindow;
                activeSheet = window.ActiveSheet;
                var sheet = (Excel.Worksheet)activeSheet;
                Assert.Equal(Origin, sheet.Name);
                selection = window.Selection;
                Assert.Equal("$H$30", ((Excel.Range)selection).Address);
                Assert.Equal(110, Convert.ToInt32((object)window.Zoom, System.Globalization.CultureInfo.InvariantCulture));
                marker = sheet.Range["A1"];
                Assert.Equal(expectedMarker, (object?)marker.Value2);
                Assert.Equal(20, window.ScrollRow);
                Assert.Equal(5, window.ScrollColumn);
            }
            finally
            {
                ComUtilities.Release(ref marker);
                ComUtilities.Release(ref selection);
                ComUtilities.Release(ref activeSheet);
                ComUtilities.Release(ref window);
            }
        });
}
