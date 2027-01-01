using System.Globalization;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Utilities;

namespace Sbroenne.ExcelMcp.Core.Commands.Screenshot;

public partial class ScreenshotCommands
{
    /// <inheritdoc />
    public ScreenshotResult CaptureForm(IExcelBatch batch, string formWindowId, ScreenshotQuality quality = ScreenshotQuality.Medium)
    {
        if (string.IsNullOrEmpty(formWindowId) || !formWindowId.StartsWith("0x", StringComparison.Ordinal)
            || !nint.TryParse(formWindowId.AsSpan(2), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var hwnd)
            || hwnd == 0 || ExcelProcessWindowProbe.WindowId(hwnd) != formWindowId)
            throw new ArgumentException("Use the exact windowId from process-diagnostics.", nameof(formWindowId));
        if (batch is not ExcelBatch owner || owner.ObserveOwnedWorkbookProcess() is not { } identity)
            throw new InvalidOperationException("Form capture requires a live owned Excel session.");

        return batch.Execute((ctx, ct) => DpiAwareness.Execute<ScreenshotResult>(() =>
        {
            ExcelProcessWindow VerifyTarget()
            {
                ct.ThrowIfCancellationRequested();
                if (owner.ObserveOwnedWorkbookProcess() != identity)
                    throw new InvalidOperationException("The owning Excel process changed.");
                ctx.VerifySoleActiveWorkbook();
                var parent = ExcelProcessWindowProbe.WindowId(ctx.App.Hwnd);
                return RequireForm(ExcelProcessWindowProbe.Read(identity, ct), formWindowId, parent);
            }

            var target = VerifyTarget();
            var bounds = WindowCapture.GetWindowBounds(hwnd);
            if (bounds.Width is <= 0 or > 4096 || bounds.Height is <= 0 or > 4096
                || target.Bounds != new ExcelProcessWindowBounds(bounds.Left, bounds.Top, bounds.Right, bounds.Bottom))
                throw new InvalidOperationException("Form bounds changed or exceed the capture limit.");

            using var image = WindowCapture.CaptureWindow(hwnd, bounds);
            if (VerifyTarget() != target)
                throw new InvalidOperationException("The form changed during capture.");
            EnsureWindowRendered(image);
            var encoded = ScreenshotEncoder.Encode(image, quality);
            ct.ThrowIfCancellationRequested();
            return new ScreenshotResult
            {
                Success = true,
                FormWindowId = formWindowId,
                ImageBase64 = Convert.ToBase64String(encoded.Data),
                MimeType = encoded.MimeType,
                Width = encoded.Width,
                Height = encoded.Height,
                Message = $"Captured VBA form {formWindowId} ({encoded.Width}x{encoded.Height}px)."
            };
        }));
    }

    internal static ExcelProcessWindow RequireForm(ExcelProcessWindowSnapshot snapshot, string id, string parent)
    {
        if (snapshot.Status == ExcelProcessWindowStatus.Observed
            && snapshot.Windows.SingleOrDefault(window => window.WindowId == parent) is { Kind: ExcelProcessWindowProbe.MainKind, IsEnabled: true }
            && snapshot.Windows.SingleOrDefault(window => window.WindowId == id)
                is { Kind: ExcelProcessWindowProbe.FormKind, IsVisible: true, IsEnabled: true } form && form.OwnerWindowId == parent)
            return form;
        throw new InvalidOperationException("No matching visible modeless VBA form on the active workbook window.");
    }
}
