using System.Runtime.ExceptionServices;
using System.Text.Json;
using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

public sealed partial class PageLayoutPersistenceTests
{
    [Fact]
    public Task AuditExport_RespectsSheetOrderAndPublishesOnlyCompletePdf() =>
        WithReportAsync(async report =>
        {
            FixedFormatExportPrerequisite.RequireUsableDefaultPrinter();
            var pdf = report.Pdf;
            async Task Reject(object args, string error)
            {
                var response = await report.Service.ProcessAsync(new ServiceRequest
                {
                    Command = "workbook.export-print-areas",
                    SessionId = report.Session,
                    Args = JsonSerializer.Serialize(args, ServiceProtocol.JsonOptions)
                });
                Assert.False(response.Success);
                Assert.Contains(error, response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
                Assert.False(File.Exists(pdf));
                Assert.Empty(Directory.GetFiles(Path.GetDirectoryName(pdf)!, ".excelmcp.*"));
            }

            const string other = "Second, report";
            foreach (var sheetName in new[] { "Opening", other })
            {
                await report.Run("sheet.create", new { sheetName });
                await report.Run("range.set-values", new
                {
                    sheetName,
                    rangeAddress = "A1:A3",
                    values = new object[][] { [sheetName == other ? "Final" : "First"], ["Omit"], ["Middle"] }
                });
                await report.Run("range.set-formulas", new
                {
                    sheetName,
                    rangeAddress = "B1:B3",
                    formulas = new string[][] { [sheetName == other ? "=300+33" : "=100+11"], ["=0"], ["=200+22"] }
                });
                await report.Run("worksheetstyle.set-page-setup", new
                {
                    sheetName,
                    pageSetupOptions = new { printArea = sheetName == other ? "A1:B1" : "A1:B1,A3:B3" }
                });
            }
            var selection = new { sheetNames = new[] { "Opening", other }, targetPath = pdf };
            await Reject(selection, "read-only");
            await report.SaveAndOpenAuditAsync();
            await Reject(new { sheetName = other, selection.sheetNames, targetPath = pdf }, "exactly one");
            await Reject(new { selection.sheetNames, areaIndices = "1", targetPath = pdf }, "area");
            await Reject(new { sheetNames = new[] { selection.sheetNames[0], "opening" }, targetPath = pdf }, "unique");
            await Reject(new { sheetNames = new[] { selection.sheetNames[0], "Missing" }, targetPath = pdf }, "visible worksheet");
            var exported = await report.Run("workbook.export-print-areas", selection);
            Assert.Equal(3, exported.GetProperty("pageCount").GetInt32());
            Assert.Empty(exported.GetProperty("areaIndices").EnumerateArray());
            var sheets = exported.GetProperty("sheets").EnumerateArray().ToArray();
            Assert.Equal(selection.sheetNames, sheets.Select(item => item.GetProperty("sheetName").GetString()));
            Assert.Equal<int>([2, 1], sheets.Select(item => item.GetProperty("pageCount").GetInt32()));
            Assert.Equal<int>([1, 2], sheets[0].GetProperty("areaIndices").EnumerateArray().Select(i => i.GetInt32()));
            Assert.Equal(1, Assert.Single(sheets[1].GetProperty("areaIndices").EnumerateArray()).GetInt32());
            using (var document = UglyToad.PdfPig.PdfDocument.Open(pdf))
            {
                Assert.Equal(3, document.NumberOfPages);
                VerifyPage(1, "First", "111");
                VerifyPage(2, "Middle", "222");
                VerifyPage(3, "Final", "333");

                void VerifyPage(int page, string marker, string result)
                {
                    string text = document.GetPage(page).Text;
                    Assert.Contains(marker, text);
                    Assert.Contains(result, text);
                    Assert.DoesNotContain("Omit", text);
                    Assert.DoesNotContain("#", text);
                }
            }
            Assert.Empty(Directory.GetFiles(Path.GetDirectoryName(pdf)!, ".excelmcp.*"));
        });

    private sealed class ReportSession(ExcelMcpService service, string path)
    {
        public ExcelMcpService Service => service;
        public string Path => path;
        public string Pdf => System.IO.Path.ChangeExtension(path, ".pdf");
        public string? Session { get; set; }
        public byte[]? Original { get; private set; }

        public async Task<JsonElement> Run(string command, object args)
        {
            using var result = await Send(service, Session, command, args);
            return result.RootElement.Clone();
        }

        public async Task SaveAndOpenAuditAsync()
        {
            await Dispatch(service, Session, "session.close", new { save = true });
            Session = null;
            Original = File.ReadAllBytes(path);
            Session = (await Run("session.open", new { filePath = path, readOnly = true })).GetProperty("sessionId").GetString();
            Assert.False(string.IsNullOrEmpty(Session));
        }
    }

    private static async Task WithReportAsync(Func<ReportSession, Task> test)
    {
        var directory = Directory.CreateTempSubdirectory("ordered-print-");
        var service = new ExcelMcpService();
        using var processes = new TestExcelProcessScope();
        var report = new ReportSession(service, Path.Combine(directory.FullName, "report.xlsx"));
        Exception? failure = null;
        try
        {
            report.Session = (await report.Run("session.create", new { filePath = report.Path })).GetProperty("sessionId").GetString();
            Assert.False(string.IsNullOrEmpty(report.Session));
            await test(report);
        }
        catch (Exception exception) { failure = exception; }
        finally
        {
            if (report.Session is not null)
            {
                try { await Dispatch(service, report.Session, "session.close", new { save = false }); }
                catch (Exception exception) { failure = PersistentServiceCleanupFailures.Combine(failure, exception); }
            }
            try { service.Dispose(); }
            catch (Exception exception) { failure = PersistentServiceCleanupFailures.Combine(failure, exception); }
            if (processes.FindLeftovers() is { } leftover)
                failure = PersistentServiceCleanupFailures.Combine(failure, leftover);
            if (report.Original is not null)
            {
                try { Assert.Equal(report.Original, File.ReadAllBytes(report.Path)); }
                catch (Exception exception) { failure = PersistentServiceCleanupFailures.Combine(failure, exception); }
            }
            try { directory.Delete(recursive: true); }
            catch (Exception exception) { failure = PersistentServiceCleanupFailures.Combine(failure, exception); }
        }
        if (failure is not null)
            ExceptionDispatchInfo.Capture(failure).Throw();
    }
}
