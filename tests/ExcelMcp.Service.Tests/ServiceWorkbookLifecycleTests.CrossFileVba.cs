using System.Text.Json;
using Sbroenne.ExcelMcp.Core.Models;
using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

public sealed partial class ServiceWorkbookLifecycleTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task CrossFile_IrmPreflight_ReleasesBothClaimsWithoutExcel(bool move)
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            string sourceFile = Path.Join(directory, "source.xlsx");
            string targetFile = Path.Join(directory, "target.xlsx");
            string source = await CreateSessionAsync(service, sourceFile);
            sessions[source] = 0;
            await CreateSheetAsync(service, source, "Keep");
            await CloseSessionAsync(service, source, save: true);
            sessions.TryRemove(source, out _);
            Sbroenne.ExcelMcp.Tests.Helpers.OleDataSpaceTestFile.Write(targetFile, "DRMEncryptedDataSpace");
            var beforeSource = await File.ReadAllBytesAsync(sourceFile);
            var beforeTarget = await File.ReadAllBytesAsync(targetFile);
            for (int attempt = 0; attempt < 2; attempt++)
            {
                var response = await service.ProcessAsync(new ServiceRequest
                {
                    Command = move ? "sheet.move-to-file" : "sheet.copy-to-file",
                    Args = JsonSerializer.Serialize(new { sourceFile, sourceSheet = "Sheet1", targetFile })
                });
                if (response.SessionId is { } retained)
                    sessions[retained] = 0;
                Assert.False(response.Success);
                Assert.Contains("IRM/AIP", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
                Assert.Null(response.SessionId);
                await AssertSessionIdsAsync(service);
            }
            Assert.Equal(beforeSource, await File.ReadAllBytesAsync(sourceFile));
            Assert.Equal(beforeTarget, await File.ReadAllBytesAsync(targetFile));
            string reopened = await OpenSessionAsync(service, sourceFile);
            sessions[reopened] = 0;
            await CloseSessionAsync(service, reopened, save: false);
            sessions.TryRemove(reopened, out _);
        });
    }

    [Theory]
    [InlineData(false, ".xlsx")]
    [InlineData(true, ".xlsx")]
    [InlineData(false, ".xlsm")]
    [InlineData(true, ".xlsm")]
    public async Task CrossFile_WorksheetWithCode_NeverReportsANativeNoOpAsSuccess(bool move, string extension)
    {
        await RunWithCleanupAsync(async (service, directory, sessions) =>
        {
            string sourceFile = Path.Join(directory, "source.xlsm");
            string targetFile = Path.Join(directory, "target" + extension);
            string source = await CreateSessionAsync(service, sourceFile);
            sessions[source] = 0;
            await WriteMarkerAsync(service, source, "Source marker");
            await CreateSheetAsync(service, source, "Keep");
            const string sourceSheet = "CarriesCode";
            await SendAsync("sheet.rename", source, new { oldName = "Sheet1", newName = sourceSheet });
            // Excel can leave CodeName empty until the new VBA project is materialized.
            await SendAsync("vba.list", source, new { });
            var moduleName = await ReadCodeNameAsync(source);
            var view = await SendAsync("vba.view", source, new { moduleName });
            using var module = JsonDocument.Parse(view.Result!);
            var expectedSourceHash = module.RootElement.GetProperty("sourceHash").GetString();
            await SendAsync("vba.replace-module", source, new
            {
                moduleName,
                expectedSourceHash,
                vbaCode = "Option Explicit\r\nPublic Function ReadOnlyMarker() As Long\r\n    ReadOnlyMarker = 17\r\nEnd Function"
            });
            await AssertCodeOnSourceSheetAsync(source);
            await CloseSessionAsync(service, source, save: true);
            sessions.TryRemove(source, out _);
            string target = await CreateSessionAsync(service, targetFile);
            sessions[target] = 0;
            await WriteMarkerAsync(service, target, "Target marker");
            await CloseSessionAsync(service, target, save: true);
            sessions.TryRemove(target, out _);
            var beforeSource = await File.ReadAllBytesAsync(sourceFile);
            var beforeTarget = await File.ReadAllBytesAsync(targetFile);

            var response = await service.ProcessAsync(new ServiceRequest
            {
                Command = move ? "sheet.move-to-file" : "sheet.copy-to-file",
                Args = JsonSerializer.Serialize(new { sourceFile, sourceSheet, targetFile })
            });
            if (response.SessionId is { } retained)
                sessions[retained] = 0;

            if (!response.Success)
            {
                Assert.False(string.IsNullOrWhiteSpace(response.SessionId));
                if (extension == ".xlsx")
                {
                    Assert.Equal("InvalidInput", response.ErrorCategory);
                    Assert.Contains("macro-free", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
                }
                else
                {
                    Assert.Equal(nameof(OperationCompletionUnconfirmedException), response.ExceptionType);
                    using var state = JsonDocument.Parse(response.PartialState!);
                    Assert.Equal("unknown", state.RootElement.GetProperty("outcome").GetString());
                    Assert.True(state.RootElement.GetProperty("retained").GetBoolean());
                    Assert.False(state.RootElement.GetProperty("operation").GetProperty("executionPending").GetBoolean());
                    Assert.Contains("destination worksheet count", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
                    Assert.Contains("worksheet count of 2, but Excel reported 1.", response.InnerError, StringComparison.Ordinal);
                }
                await AssertSheetsAsync(response.SessionId!, sourceFile, sourceSheet, "Keep");
                await AssertSheetsAsync(response.SessionId!, targetFile, "Sheet1");
                Assert.Equal(beforeSource, ReadSharedWorkbookBytes(sourceFile));
                Assert.Equal(beforeTarget, ReadSharedWorkbookBytes(targetFile));
                await CloseSessionAsync(service, response.SessionId!, save: false);
                sessions.TryRemove(response.SessionId!, out _);
                Assert.Equal(beforeSource, await File.ReadAllBytesAsync(sourceFile));
                Assert.Equal(beforeTarget, await File.ReadAllBytesAsync(targetFile));
                return;
            }

            // Some Excel versions can complete this transfer. Verify both saved files after reopening.
            Assert.Equal(".xlsm", extension);
            Assert.Null(response.SessionId);
            if (!move)
            {
                using var copy = JsonDocument.Parse(response.Result!);
                Assert.Equal(targetFile, copy.RootElement.GetProperty("targetFile").GetString(), ignoreCase: true);
                Assert.Equal(sourceSheet, copy.RootElement.GetProperty("targetSheetName").GetString());
            }
            await CheckSavedFileAsync(targetFile, true);
            await CheckSavedFileAsync(sourceFile, !move);

            async Task CheckSavedFileAsync(string path, bool transferred)
            {
                var id = await OpenSessionAsync(service, path);
                sessions[id] = 0;
                var original = path == targetFile ? "Sheet1" : "Keep";
                await AssertSheetsAsync(id, path, transferred ? [sourceSheet, original] : [original]);
                if (path == targetFile)
                    Assert.Equal("Target marker", await ReadMarkerAsync(service, id));
                if (transferred)
                    await AssertCodeOnSourceSheetAsync(id);
                await CloseSessionAsync(service, id, save: false);
                sessions.TryRemove(id, out _);
            }

            async Task AssertSheetsAsync(string id, string filePath, params string[] expected)
            {
                var list = await SendAsync("sheet.list", id, new { filePath });
                using var result = JsonDocument.Parse(list.Result!);
                var actual = result.RootElement.GetProperty("worksheets").EnumerateArray()
                    .Select(sheet => sheet.GetProperty("name").GetString()).Order(StringComparer.Ordinal);
                Assert.Equal(expected, actual);
            }

            async Task<string> ReadCodeNameAsync(string id)
            {
                var inspect = await SendAsync("workbook.inspect", id, new { includeApplication = true });
                using var book = JsonDocument.Parse(inspect.Result!);
                var sheet = Assert.Single(book.RootElement.GetProperty("applicationMap").GetProperty("worksheets")
                    .EnumerateArray(), item => item.GetProperty("name").GetString() == sourceSheet);
                var codeName = sheet.GetProperty("codeName").GetString();
                Assert.False(string.IsNullOrWhiteSpace(codeName));
                return codeName;
            }

            async Task AssertCodeOnSourceSheetAsync(string id)
            {
                Assert.Equal("Source marker", await ReadMarkerAsync(service, id, sourceSheet));
                // Excel may assign a new CodeName because the target already has Sheet1.
                var codeName = await ReadCodeNameAsync(id);
                var scripts = await SendAsync("vba.list", id, new { });
                using var modules = JsonDocument.Parse(scripts.Result!);
                int markers = 0;
                foreach (var script in modules.RootElement.GetProperty("scripts").EnumerateArray())
                {
                    var name = script.GetProperty("name").GetString();
                    var read = await SendAsync("vba.view", id, new { moduleName = name });
                    using var code = JsonDocument.Parse(read.Result!);
                    if (code.RootElement.GetProperty("code").GetString()!.Contains("ReadOnlyMarker = 17", StringComparison.Ordinal))
                    {
                        Assert.Equal(codeName, name);
                        markers++;
                    }
                }
                Assert.Equal(1, markers);
            }

            async Task<ServiceResponse> SendAsync(string command, string id, object args)
            {
                var result = await service.ProcessAsync(new ServiceRequest
                {
                    Command = command,
                    SessionId = id,
                    Args = JsonSerializer.Serialize(args, ServiceProtocol.JsonOptions)
                });
                RequireSuccess(result);
                return result;
            }
        });
    }
}
