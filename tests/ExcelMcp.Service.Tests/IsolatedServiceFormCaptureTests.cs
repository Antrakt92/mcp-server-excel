using System.Text.Json;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Utilities;
using Xunit;
using Vbe = Microsoft.Vbe.Interop;

namespace Sbroenne.ExcelMcp.Service.Tests;

[Collection("ServiceWorkflow")]
[Trait("Category", "Integration")]
[Trait("Layer", "Service")]
[Trait("RequiresExcel", "true")]
[Trait("Feature", "Screenshot")]
public sealed class IsolatedServiceFormCaptureTests : IAsyncLifetime, IDisposable
{
    // A visible session like the worksheet screenshot tests, with its own disposable VBA project.
    private sealed class FormFixture() : PersistentServiceWorkbookFixture("FormCapture.xlsm", show: true)
    {
    }

    private readonly FormFixture _fixture = new();

    public Task InitializeAsync() => _fixture.InitializeAsync();
    public Task DisposeAsync() => _fixture.DisposeAsync();

    public void Dispose()
    {
        _fixture.Dispose();
        GC.SuppressFinalize(this);
    }

    [Fact]
    public async Task CaptureForm_VisibleModelessPanel_ReturnsItsPixelsAndRefusesTheClosedWindow()
    {
        _fixture.ExecuteRawVerification((context, _) =>
        {
            context.VerifySoleActiveWorkbook();
            context.Book.EnableAutoRecover = false;
            Vbe.VBProject? project = null;
            Vbe.VBComponents? components = null;
            Vbe.VBComponent? form = null;
            try
            {
                project = context.Book.VBProject;
                components = project.VBComponents;
                form = components.Add(Vbe.vbext_ComponentType.vbext_ct_MSForm);
                form.Name = "MarkerPanel";
                Assert.Equal("MarkerPanel", form.Name);
            }
            finally
            {
                ComUtilities.Release(ref form);
                ComUtilities.Release(ref components);
                ComUtilities.Release(ref project);
            }
        });
        await _fixture.SendAsync("vba.import", new { moduleName = "CaptureProbe", vbaCode = FixtureCode });
        Assert.Null(VisiblePanel());

        ExcelProcessWindow? panel = null;
        var failure = await Record.ExceptionAsync(async () =>
        {
            await InvokeAsync("ShowMarker", "shown");
            panel = Assert.IsType<ExcelProcessWindow>(VisiblePanel());
            var response = await _fixture.SendAsync("screenshot.capture-form",
                new { formWindowId = panel.WindowId, quality = "High" });
            using var json = JsonDocument.Parse(response.Result!);
            AssertPanelImage(json.RootElement, panel);
            Assert.Equal(panel, VisiblePanel());
        });
        try
        {
            await InvokeAsync("CloseMarker", "closed");
            Assert.Null(VisiblePanel());
        }
        catch (Exception error)
        {
            failure = PersistentServiceCleanupFailures.Combine(failure, error);
        }
        PersistentServiceCleanupFailures.ThrowIfFailed(failure);

        Assert.NotNull(panel);
        var refused = await _fixture.SendForFailureAsync("screenshot.capture-form",
            new { formWindowId = panel.WindowId, quality = "High" });
        Assert.Contains("No matching visible modeless VBA form", refused.ErrorMessage, StringComparison.Ordinal);
        Assert.DoesNotContain("imageBase64", refused.Result ?? string.Empty, StringComparison.OrdinalIgnoreCase);
        Assert.Null(VisiblePanel());
    }

    private async Task InvokeAsync(string procedure, string expected)
    {
        var response = await _fixture.SendAsync("vba.invoke", new { procedureName = $"CaptureProbe.{procedure}" });
        using var json = JsonDocument.Parse(response.Result!);
        Assert.Equal("string", json.RootElement.GetProperty("returnKind").GetString());
        Assert.Equal(expected, json.RootElement.GetProperty("value").GetString());
    }

    // process-diagnostics lives on the controller. Sample the same owned process inside this Service fixture.
    private ExcelProcessWindow? VisiblePanel() => _fixture.ExecuteRawVerification((context, token) =>
    {
        context.VerifySoleActiveWorkbook();
        var process = Assert.IsType<ExcelProcessIdentity>(context.ProcessIdentity);
        var snapshot = DpiAwareness.Execute(() => ExcelProcessWindowProbe.Read(process, token));
        Assert.Equal(ExcelProcessWindowStatus.Observed, snapshot.Status);
        var owner = ExcelProcessWindowProbe.WindowId(context.App.Hwnd);
        var main = Assert.Single(snapshot.Windows, window => window.WindowId == owner);
        Assert.Equal(ExcelProcessWindowProbe.MainKind, main.Kind);
        Assert.True(main.IsVisible && main.IsEnabled);
        var form = snapshot.Windows.SingleOrDefault(window => window.Kind == ExcelProcessWindowProbe.FormKind && window.IsVisible);
        if (form is not null)
        {
            Assert.Equal(owner, form.OwnerWindowId);
            Assert.True(form.IsEnabled);
        }
        return form;
    });

    private static void AssertPanelImage(JsonElement result, ExcelProcessWindow panel)
    {
        Assert.Equal(panel.WindowId, result.GetProperty("formWindowId").GetString());
        Assert.False(result.TryGetProperty("sheetName", out _));
        Assert.False(result.TryGetProperty("rangeAddress", out _));
        Assert.Equal("image/png", result.GetProperty("mimeType").GetString());
        using var stream = new MemoryStream(result.GetProperty("imageBase64").GetBytesFromBase64());
        using var bitmap = new Bitmap(stream);
        Assert.Equal(panel.Bounds.Right - panel.Bounds.Left, bitmap.Width);
        Assert.Equal(panel.Bounds.Bottom - panel.Bounds.Top, bitmap.Height);
        Assert.Equal(bitmap.Width, result.GetProperty("width").GetInt32());
        Assert.Equal(bitmap.Height, result.GetProperty("height").GetInt32());
        // Check the form background and a dynamic label well inside their respective halves.
        Assert.Equal(Color.FromArgb(211, 37, 119).ToArgb(), bitmap.GetPixel(bitmap.Width / 4, bitmap.Height / 2).ToArgb());
        Assert.Equal(Color.FromArgb(23, 191, 157).ToArgb(), bitmap.GetPixel(3 * bitmap.Width / 4, bitmap.Height / 2).ToArgb());
    }

    private const string FixtureCode = """
        Option Explicit
        Public Function ShowMarker() As String
            On Error GoTo Failed
            Dim marker As Object
            With MarkerPanel
                .Caption = "Synthetic panel"
                .Width = 240
                .Height = 160
                .BackColor = RGB(211, 37, 119)
                Set marker = .Controls.Add("Forms.Label.1", "RightMarker", True)
                marker.Caption = ""
                marker.BackStyle = 1
                marker.BackColor = RGB(23, 191, 157)
                marker.Left = .InsideWidth / 2
                marker.Top = 0
                marker.Width = .InsideWidth / 2
                marker.Height = .InsideHeight
                .Show vbModeless
                .Repaint
            End With
            ShowMarker = "shown"
            Exit Function
        Failed:
            ShowMarker = "show error " & CStr(Err.Number)
        End Function

        Public Function CloseMarker() As String
            On Error GoTo Failed
            Dim panel As Object
            For Each panel In VBA.UserForms
                If panel.Name = "MarkerPanel" Then
                    Unload panel
                    Exit For
                End If
            Next panel
            CloseMarker = "closed"
            Exit Function
        Failed:
            CloseMarker = "close error " & CStr(Err.Number)
        End Function
        """;
}
