using System.Text.Json;
using Sbroenne.ExcelMcp.CLI.Tests.Helpers;
using Sbroenne.ExcelMcp.Service;
using Xunit;

namespace Sbroenne.ExcelMcp.CLI.Tests.Integration;

[Collection("Service")]
[Trait("Layer", "CLI")]
[Trait("Category", "Integration")]
[Trait("Feature", "Batch")]
[Trait("RequiresExcel", "false")]
[Trait("Speed", "Fast")]
public sealed class BatchResultShapeTests
{
    [Theory]
    [InlineData(false, """{"closeTimingsMs":{"save":1}}""")]
    [InlineData(true, """{"saved":false}""")]
    [InlineData(true, """{"saved":true,"sessionId":"other"}""")]
    [InlineData(true, """{"saved":true,"partialState":{"outcome":"unknown"}}""")]
    public async Task CloseWithSave_DoesNotContinueOnUnconfirmedReceipt(bool batch, string payload)
    {
        var requests = new List<ServiceRequest>();
        var result = await InProcessCliHelper.RunAsync(
            batch ? ["batch", "--session", "target"] : ["session", "close", "--session", "target", "--save"],
            request =>
            {
                requests.Add(request);
                return new ServiceResponse { Success = true, SessionId = request.SessionId, Result = payload };
            },
            batch ? """[{"command":"session.close","args":{"save":true}},{"command":"sheet.list"}]""" : "");

        Assert.Equal("session.close", Assert.Single(requests).Command);
        Assert.Equal(1, result.ExitCode);
        using var output = JsonDocument.Parse(result.Stdout);
        var root = output.RootElement;
        Assert.False(root.GetProperty("success").GetBoolean());
        Assert.Equal("InvalidResponse", root.GetProperty("error").GetProperty("category").GetString());
        Assert.Equal("target", root.GetProperty("error").GetProperty("sessionId").GetString());
        Assert.Equal("unknown", root.GetProperty("partialState").GetProperty("outcome").GetString());
        if (!batch)
            Assert.Equal(1, root.GetProperty("data").GetProperty("closeTimingsMs").GetProperty("save").GetInt32());
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task Close_PreservesTimingsAndOriginalFailure(bool success, bool batch)
    {
        var result = await InProcessCliHelper.RunAsync(
            batch ? ["batch", "--session", "target"] : ["session", "close", "--session", "target", "--save"],
            request =>
            {
                Assert.Equal("session.close", request.Command);
                return new ServiceResponse
                {
                    Success = success,
                    Command = request.Command,
                    SessionId = request.SessionId,
                    ErrorCategory = success ? null : "ComInterop",
                    ErrorMessage = success ? null : "Original error",
                    HResult = success ? null : "0x800A03EC",
                    PartialState = success ? null : """{"retained":true}""",
                    Result = success
                        ? """{"saved":true,"closeTimingsMs":{"save":31.25,"workbook-close":0}}"""
                        : """{"closeTimingsMs":{"save":31.25,"workbook-close":0}}"""
                };
            },
            batch ? """{"command":"session.close","args":{"save":true}}""" : "");
        Assert.Equal(success ? 0 : 1, result.ExitCode);
        using var output = JsonDocument.Parse(result.Stdout);
        var root = output.RootElement;
        Assert.Equal(success, root.GetProperty("success").GetBoolean());
        var timings = root.GetProperty("data").GetProperty("closeTimingsMs");
        Assert.Equal(31.25, timings.GetProperty("save").GetDouble());
        Assert.Equal(0, timings.GetProperty("workbook-close").GetDouble());
        if (!success)
        {
            Assert.Equal("Original error", root.GetProperty("error").GetProperty("message").GetString());
            Assert.Equal("0x800A03EC", root.GetProperty("error").GetProperty("hresult").GetString());
            Assert.True(root.GetProperty("partialState").GetProperty("retained").GetBoolean());
        }
    }

    [Theory]
    [InlineData("session.list")]
    [InlineData("Session.LIST")]
    public async Task Batch_SessionList_KeepsActualSessionResult(string command)
    {
        using var service = new ExcelMcpService();
        var result = await InProcessCliHelper.RunAsync(["batch"],
            request => service.ProcessAsync(request).GetAwaiter().GetResult(),
            $$"""{"command":"{{command}}"}""");

        Assert.Equal(0, result.ExitCode);
        using var output = JsonDocument.Parse(result.Stdout);
        Assert.True(output.RootElement.GetProperty("success").GetBoolean());
        var data = output.RootElement.GetProperty("data");
        Assert.Equal("running", data.GetProperty("daemonState").GetString());
        Assert.Empty(data.GetProperty("sessions").EnumerateArray());
    }

    [Theory]
    [InlineData(@"C:\synthetic\MixedCase.xlsx")]
    [InlineData(@"nested\MixedCase.xlsx")]
    public async Task Batch_MixedCaseSaveAs_PreservesControllerCommandAndBindsOutputPath(string targetPath)
    {
        var input = JsonSerializer.Serialize(new { command = "Workbook.SAVE-AS", args = new { targetPath, overwrite = false } });
        var result = await InProcessCliHelper.RunAsync(["batch", "--session", "target"],
            request =>
            {
                Assert.Equal("workbook.save-as", request.Command);
                Assert.Equal("target", request.SessionId);
                using var args = JsonDocument.Parse(request.Args!);
                Assert.Equal(Path.GetFullPath(targetPath, Environment.CurrentDirectory), args.RootElement.GetProperty("targetPath").GetString());
                Assert.False(args.RootElement.GetProperty("overwrite").GetBoolean());
                return new ServiceResponse { Success = true, Result = """{"success":true}""" };
            },
            input);

        Assert.Equal(0, result.ExitCode);
        using var output = JsonDocument.Parse(result.Stdout);
        Assert.Equal("Workbook.SAVE-AS", output.RootElement.GetProperty("command").GetString());
        Assert.True(output.RootElement.GetProperty("success").GetBoolean());
    }

    [Theory]
    [InlineData("session.open", """{"filePath":"C:\\synthetic\\book.xlsx"}""")]
    [InlineData("session.create", """{"filePath":"C:\\synthetic\\book.xlsx"}""")]
    [InlineData("session.attach", """{"workbookId":"selection"}""")]
    [InlineData("session.test", """{"filePath":"C:\\synthetic\\book.xlsx"}""")]
    public async Task Batch_WorkbookSelectionDoesNotUsePreviousSession(
        string command, string args)
    {
        var requests = new List<ServiceRequest>();
        var input = JsonSerializer.Serialize(new[]
        {
            new { command, args = JsonSerializer.Deserialize<JsonElement>(args) },
            new { command = "session.notices", args = JsonSerializer.Deserialize<JsonElement>("{}") }
        });
        var result = await InProcessCliHelper.RunAsync(["batch", "--session", "previous"],
            request =>
            {
                requests.Add(request);
                return new ServiceResponse
                {
                    Success = true,
                    Result = request.Command switch
                    {
                        "session.test" => """{"canOpen":true}""",
                        "session.open" or "session.create" or "session.attach" => """{"success":true,"sessionId":"selected"}""",
                        _ => """{"success":true}"""
                    }
                };
            },
            input);

        Assert.True(result.ExitCode == 0, result.Stdout + result.Stderr);
        Assert.Collection(requests,
            request =>
            {
                Assert.Equal(command, request.Command);
                Assert.Null(request.SessionId);
            },
            request =>
            {
                Assert.Equal("session.notices", request.Command);
                Assert.Equal("previous", request.SessionId);
            });
    }

    [Theory]
    [InlineData("session.list", "{}", """{"sessions":[],"running":true,"daemonState":"running"}""")]
    [InlineData("session.discover", "{}", """{"workbooks":[]}""")]
    [InlineData("session.notices", "{}", """{"notices":{"protectedView":false}}""")]
    [InlineData("session.test", """{"filePath":"C:\\synthetic\\book.xlsx"}""", """{"canOpen":true,"extension":".xlsx"}""")]
    public async Task Batch_ManualRead_KeepsArgumentsAndCompleteData(string command, string args, string response)
    {
        var calls = 0;
        var result = await InProcessCliHelper.RunAsync(["batch", "--session", "target"],
            request =>
            {
                calls++;
                using var sent = JsonDocument.Parse(request.Args!);
                using var expected = JsonDocument.Parse(args);
                Assert.True(JsonElement.DeepEquals(expected.RootElement, sent.RootElement));
                return new ServiceResponse { Success = true, Result = response };
            },
            JsonSerializer.Serialize(new { command, args = JsonSerializer.Deserialize<JsonElement>(args) }));
        Assert.Equal(1, calls);
        Assert.Equal(0, result.ExitCode);
        using var output = JsonDocument.Parse(result.Stdout);
        Assert.True(output.RootElement.GetProperty("success").GetBoolean());
        using var expectedData = JsonDocument.Parse(response);
        Assert.True(JsonElement.DeepEquals(expectedData.RootElement, output.RootElement.GetProperty("data")));
    }

    [Theory]
    [InlineData("powerquery.list")]
    [InlineData("session.list")]
    [InlineData("session.discover")]
    [InlineData("session.notices")]
    [InlineData("session.test")]
    public async Task Batch_RemovedFieldsUseNormalInvalidArgumentHandling(string command)
    {
        using var service = new ExcelMcpService();
        var result = await InProcessCliHelper.RunAsync(["batch"],
            request => service.ProcessAsync(request).GetAwaiter().GetResult(),
            $$$"""{"command":"{{{command}}}","args":{"fields":["name"]}}""");
        Assert.Equal(1, result.ExitCode);
        using var output = JsonDocument.Parse(result.Stdout);
        Assert.False(output.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("InvalidInput", output.RootElement.GetProperty("error").GetProperty("category").GetString());
        Assert.Contains("fields", output.RootElement.GetProperty("error").GetProperty("message").GetString());
    }

    [Theory]
    [InlineData("service.status", """{"fields":["running"]}""")]
    [InlineData("service.shutdown", """{"fields":["running"]}""")]
    [InlineData("service.ping", """{"fields":["running"]}""")]
    [InlineData("service.status", """{"fields":null}""")]
    [InlineData("service.shutdown", """{"fields":null}""")]
    [InlineData("service.ping", """{"fields":null}""")]
    public async Task Batch_ServiceArguments_AreRejectedWithoutConnecting(string command, string args)
    {
        var result = await InProcessCliHelper.RunAsync(["batch"],
            input: $$$"""{"command":"{{{command}}}","args":{{{args}}}}""");

        Assert.Equal(1, result.ExitCode);
        Assert.Empty(result.Stderr);
        using var output = JsonDocument.Parse(result.Stdout);
        Assert.Equal(command, output.RootElement.GetProperty("command").GetString());
        Assert.Equal(0, output.RootElement.GetProperty("index").GetInt32());
        Assert.False(output.RootElement.GetProperty("success").GetBoolean());
        var error = output.RootElement.GetProperty("error");
        Assert.Equal("InvalidInput", error.GetProperty("category").GetString());
        Assert.Contains("fields", error.GetProperty("message").GetString());
    }

    [Theory]
    [InlineData("service.status")]
    [InlineData("service.shutdown")]
    [InlineData("service.ping")]
    public async Task Batch_ServiceWithoutArguments_DispatchesNormally(string command)
    {
        var calls = 0;
        var result = await InProcessCliHelper.RunAsync(["batch"],
            request =>
            {
                calls++;
                Assert.Equal(command, request.Command);
                Assert.Equal("{}", request.Args);
                return new ServiceResponse
                {
                    Success = true,
                    Result = command == "service.status"
                        ? """{"running":true,"processId":12,"sessionCount":0,"startTime":"2026-01-01T00:00:00Z"}"""
                        : """{"running":true}"""
                };
            },
            $$$"""{"command":"{{{command}}}","args":{}}""");

        Assert.Equal(1, calls);
        Assert.Equal(0, result.ExitCode);
        using var output = JsonDocument.Parse(result.Stdout);
        Assert.True(output.RootElement.GetProperty("success").GetBoolean());
        Assert.True(output.RootElement.GetProperty("data").GetProperty("running").GetBoolean());
    }

    [Theory]
    [InlineData(null)]
    [InlineData("The service stopped, but an Excel process remained open.")]
    public async Task Batch_ShutdownAcknowledgement_PreservesAnyWarning(string? warning)
    {
        var result = await InProcessCliHelper.RunAsync(
            ["batch"],
            request =>
            {
                Assert.Equal("service.shutdown", request.Command);
                return new ServiceResponse { Success = true, PartialState = warning };
            },
            """{"command":"Service.Shutdown"}""");

        Assert.Equal(0, result.ExitCode);
        using var output = JsonDocument.Parse(result.Stdout);
        var item = output.RootElement;
        Assert.Equal(0, item.GetProperty("index").GetInt32());
        Assert.Equal("Service.Shutdown", item.GetProperty("command").GetString());
        Assert.True(item.GetProperty("success").GetBoolean());
        if (warning is null)
            Assert.False(item.TryGetProperty("partialState", out _));
        else
            Assert.Equal(warning, item.GetProperty("partialState").GetProperty("shutdownWarning").GetString());
    }

    [Fact]
    public async Task Batch_ProcessDiagnosticsRejectsJsonNullResult()
    {
        var result = await InProcessCliHelper.RunAsync(
            ["batch"],
            _ => new ServiceResponse { Success = true, Result = "null", SessionId = "target" },
            """{"command":"session.process-diagnostics","sessionId":"target"}""");

        Assert.Equal(1, result.ExitCode);
        using var output = JsonDocument.Parse(result.Stdout);
        var item = output.RootElement;
        Assert.False(item.GetProperty("success").GetBoolean());
        Assert.False(item.TryGetProperty("data", out _));
        var error = item.GetProperty("error");
        Assert.Equal("InvalidResponse", error.GetProperty("category").GetString());
        Assert.Equal("target", error.GetProperty("sessionId").GetString());
    }

    [Theory]
    [InlineData(false, false, false, null)]
    [InlineData(true, false, false, null)]
    [InlineData(false, true, false, null)]
    [InlineData(false, false, true, null)]
    [InlineData(false, true, false, """{"outcome":"unknown","marker":"retained"}""")]
    [InlineData(false, true, false, "{\"malformed_state\":")]
    public async Task Batch_MalformedReadResultReportsIndexedError(
        bool stopOnError, bool serviceFailure, bool duplicateProperty, string? partialState)
    {
        var malformed = duplicateProperty ? """{"success":true,"success":false}""" : "{\"invalid_fixture_payload\":";
        var commands = new List<string>();
        var result = await InProcessCliHelper.RunAsync(
            stopOnError ? ["batch", "--stop-on-error"] : ["batch"],
            request =>
            {
                commands.Add(request.Command);
                return request.Command == "range.get-values"
                    ? new ServiceResponse
                    {
                        Success = !serviceFailure,
                        Result = malformed,
                        SessionId = serviceFailure ? "target" : null,
                        ErrorCategory = serviceFailure ? "ServiceBusy" : null,
                        ErrorMessage = serviceFailure ? "The read was refused." : null,
                        PartialState = partialState
                    }
                    : new ServiceResponse { Success = true, Result = """{"message":"next"}""" };
            },
            """
            {"command":"range.get-values","sessionId":"target","args":{"sheetName":"Sheet1","rangeAddress":"A1"}}
            {"command":"diag.ping"}
            """);

        Assert.Equal(1, result.ExitCode);
        var completionUnconfirmed = partialState?.Contains("retained", StringComparison.Ordinal) == true;
        var mustStop = stopOnError || completionUnconfirmed;
        Assert.Equal(mustStop ? 1 : 2, commands.Count);
        Assert.Equal("range.get-values", commands[0]);
        if (!mustStop)
            Assert.Equal("diag.ping", commands[1]);
        Assert.DoesNotContain("invalid_fixture_payload", result.Stdout);
        Assert.DoesNotContain("malformed_state", result.Stdout);
        var lines = result.Stdout.Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(commands.Count, lines.Length);
        using var first = JsonDocument.Parse(lines[0]);
        Assert.Equal(0, first.RootElement.GetProperty("index").GetInt32());
        Assert.Equal("range.get-values", first.RootElement.GetProperty("command").GetString());
        Assert.False(first.RootElement.GetProperty("success").GetBoolean());
        var error = first.RootElement.GetProperty("error");
        Assert.Equal(serviceFailure ? "ServiceBusy" : "InvalidResponse", error.GetProperty("category").GetString());
        Assert.Equal("target", error.GetProperty("sessionId").GetString());
        Assert.Equal(serviceFailure ? "The read was refused." : "The daemon returned an invalid response for this read operation.",
            error.GetProperty("message").GetString());
        Assert.Equal(completionUnconfirmed, first.RootElement.TryGetProperty("partialState", out var state));
        if (completionUnconfirmed)
            Assert.Equal("retained", state.GetProperty("marker").GetString());
        if (!mustStop)
        {
            using var next = JsonDocument.Parse(lines[1]);
            Assert.Equal(1, next.RootElement.GetProperty("index").GetInt32());
            Assert.True(next.RootElement.GetProperty("success").GetBoolean());
            Assert.Equal("next", next.RootElement.GetProperty("data").GetProperty("message").GetString());
        }
    }

    [Theory]
    [InlineData(true, "{\"malformed_write_fixture\":", null, false)]
    [InlineData(false, """{"success":true,"success":false}""", """{"outcome":"completed","marker":"retained"}""", true)]
    [InlineData(false, """{"saved":false}""", """{"outcome":"unknown","outcome":"completed"}""", false)]
    [InlineData(false, """{"saved":false,"partialState":{"diagnostics":{"execution":{"complete":true,"callbackReturned":true,"callbackReturned":false}}}}""", null, false)]
    public async Task Batch_MalformedWriteResultRetainsEarlierItemsAndStops(
        bool serviceSuccess, string malformedResult, string? partialState, bool preservesState)
    {
        var commands = new List<string>();
        var result = await InProcessCliHelper.RunAsync(
            ["batch"],
            request =>
            {
                commands.Add(request.Command);
                return request.Command == "session.save"
                    ? new ServiceResponse
                    {
                        Success = serviceSuccess,
                        Result = malformedResult,
                        ErrorCategory = serviceSuccess ? null : "Permissions",
                        ErrorMessage = serviceSuccess ? null : "Original service failure.",
                        PartialState = partialState
                    }
                    : new ServiceResponse { Success = true, Result = """{"message":"first"}""" };
            },
            """
            {"command":"diag.ping"}
            {"command":"session.save","sessionId":"target"}
            {"command":"diag.ping"}
            """);

        Assert.Equal(1, result.ExitCode);
        Assert.Equal(["diag.ping", "session.save"], commands);
        Assert.DoesNotContain("malformed_write_fixture", result.Stdout);
        var lines = result.Stdout.Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(2, lines.Length);
        using var first = JsonDocument.Parse(lines[0]);
        Assert.Equal("first", first.RootElement.GetProperty("data").GetProperty("message").GetString());
        using var failed = JsonDocument.Parse(lines[1]);
        var item = failed.RootElement;
        Assert.Equal(1, item.GetProperty("index").GetInt32());
        Assert.Equal("session.save", item.GetProperty("command").GetString());
        Assert.False(item.GetProperty("success").GetBoolean());
        var error = item.GetProperty("error");
        Assert.Equal(serviceSuccess ? "InvalidResponse" : "Permissions", error.GetProperty("category").GetString());
        Assert.Equal("target", error.GetProperty("sessionId").GetString());
        var state = item.GetProperty("partialState");
        Assert.Equal("unknown", state.GetProperty("outcome").GetString());
        if (!serviceSuccess)
            Assert.Equal("Original service failure.", error.GetProperty("message").GetString());
        Assert.Equal(preservesState, state.TryGetProperty("operationPartialState", out var retained));
        if (preservesState)
        {
            Assert.Equal("completed", retained.GetProperty("outcome").GetString());
            Assert.Equal("retained", retained.GetProperty("marker").GetString());
        }
    }

    [Theory]
    [InlineData(null, false)]
    [InlineData("""{"success":true}""", false)]
    [InlineData("""{"saved":false}""", false)]
    [InlineData("""{"saved":"true"}""", false)]
    [InlineData("""{"saved":true,"sessionId":"other"}""", false)]
    [InlineData("""{"saved":true,"workbook_session_id":"other"}""", false)]
    [InlineData("""{"success":false,"sessionId":"other","errorCategory":"Busy"}""", false)]
    [InlineData("""{"saved":false,"saved":true}""", false)]
    [InlineData("""{"saved":true}""", true)]
    public async Task Batch_SaveReceipt_RequiresConfirmationBeforeDiscardingTheWorkbook(string? payload, bool confirmed)
    {
        var requests = new List<ServiceRequest>();
        var result = await InProcessCliHelper.RunAsync(["batch", "--session", "target"],
            request =>
            {
                requests.Add(request);
                return new ServiceResponse
                {
                    Success = true,
                    SessionId = request.SessionId,
                    Result = request.Command == "session.save" ? payload : """{"success":true}"""
                };
            },
            """
            {"command":"session.save"}
            {"command":"session.close","args":{"save":false}}
            """);

        Assert.Equal(confirmed ? 0 : 1, result.ExitCode);
        Assert.Equal(confirmed ? 2 : 1, requests.Count);
        Assert.Equal("session.save", requests[0].Command);
        Assert.Equal("target", requests[0].SessionId);
        Assert.Null(requests[0].Args);
        var lines = result.Stdout.Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(requests.Count, lines.Length);
        using var first = JsonDocument.Parse(lines[0]);
        var item = first.RootElement;
        Assert.Equal(0, item.GetProperty("index").GetInt32());
        Assert.Equal("session.save", item.GetProperty("command").GetString());
        Assert.Equal(confirmed, item.GetProperty("success").GetBoolean());
        if (!confirmed)
        {
            Assert.Equal("InvalidResponse", item.GetProperty("error").GetProperty("category").GetString());
            Assert.Equal("unknown", item.GetProperty("partialState").GetProperty("outcome").GetString());
            return;
        }

        Assert.True(item.GetProperty("data").GetProperty("saved").GetBoolean());
        Assert.Equal("session.close", requests[1].Command);
        Assert.Equal("target", requests[1].SessionId);
        using var closeArgs = JsonDocument.Parse(requests[1].Args!);
        Assert.False(closeArgs.RootElement.GetProperty("save").GetBoolean());
        using var close = JsonDocument.Parse(lines[1]);
        Assert.Equal("session.close", close.RootElement.GetProperty("command").GetString());
        Assert.True(close.RootElement.GetProperty("success").GetBoolean());
    }

    [Theory]
    [InlineData(true, "InvalidResponse")]
    [InlineData(false, "Busy")]
    public async Task SaveReceipt_RejectsRepliesForAnUnrelatedSession(bool delivered, string category)
    {
        var result = await InProcessCliHelper.RunAsync(["session", "save", "--session", "target"],
            request => new ServiceResponse
            {
                Success = delivered,
                SessionId = "other",
                ErrorCategory = delivered ? null : "Busy",
                Result = delivered ? """{"saved":true}""" : null
            });

        Assert.Equal(1, result.ExitCode);
        using var output = JsonDocument.Parse(result.Stdout);
        var item = output.RootElement;
        Assert.False(item.GetProperty("success").GetBoolean());
        Assert.Equal("target", item.GetProperty("error").GetProperty("sessionId").GetString());
        Assert.Equal(category, item.GetProperty("error").GetProperty("category").GetString());
        Assert.Equal("unknown", item.GetProperty("partialState").GetProperty("outcome").GetString());
    }

    [Fact]
    public async Task Batch_InvalidTypePreservesOriginalCauseWithoutDispatch()
    {
        var result = await InProcessCliHelper.RunAsync(["batch"],
            input: """{"command":"calculationmode.calculate","args":{"scope":5}}""");
        Assert.Equal(1, result.ExitCode);
        using var output = JsonDocument.Parse(result.Stdout);
        var error = output.RootElement.GetProperty("error");
        Assert.Equal("ArgumentException", error.GetProperty("exceptionType").GetString());
        Assert.Contains("String", error.GetProperty("innerError").GetString());
    }

    [Fact]
    public async Task Batch_ItemTimingExcludesEarlierCommands()
    {
        var result = await InProcessCliHelper.RunAsync(["batch"],
            request =>
            {
                if (request.Command == "diag.ping")
                    Thread.Sleep(300);
                return new ServiceResponse { Success = true, Result = """{"success":true,"message":"done"}""" };
            },
            """
            {"command":"diag.ping"}
            {"command":"diag.echo","args":{"message":"fast"}}
            """);
        Assert.Equal(0, result.ExitCode);
        var lines = result.Stdout.Split('\n', StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(2, lines.Length);
        using var first = JsonDocument.Parse(lines[0]);
        using var second = JsonDocument.Parse(lines[1]);
        Assert.True(first.RootElement.GetProperty("durationMs").GetInt64() >= 300);
        Assert.InRange(second.RootElement.GetProperty("durationMs").GetInt64(), 0, 250);
        Assert.Equal("diag.echo", second.RootElement.GetProperty("command").GetString());
        Assert.Equal("done", second.RootElement.GetProperty("data").GetProperty("message").GetString());
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task Batch_RepeatedCommands_HaveDistinctIndexes(bool arrayInput, bool fileInput)
    {
        const string first = """{"command":"range.set-values","args":{"sheetName":"Sales","rangeAddress":"A2:B3","values":[["private-value",2],[3,4]]}}""";
        const string second = """{"command":"range.set-values","args":{"values":[[5,6]],"rangeAddress":"B5:C5","sheetName":"Forecast"}}""";
        var input = arrayInput ? $"[{first},{second}]" : $"{first}\n{second}";
        var filePath = Path.Combine(Path.GetTempPath(), $"BatchSummary_{Guid.NewGuid():N}.json");
        var requests = new List<ServiceRequest>();
        try
        {
            if (fileInput)
            {
                await File.WriteAllTextAsync(filePath, input);
            }

            var result = await InProcessCliHelper.RunAsync(
                fileInput ? ["batch", "--input", filePath, "--session", "session"] : ["batch", "--session", "session"],
                request =>
                {
                    requests.Add(request);
                    return new ServiceResponse { Success = true, Result = """{"success":true}""" };
                },
                fileInput ? "" : input);

            Assert.Equal(0, result.ExitCode);
            AssertProgress(result.Stderr, 2, (1, "range.set-values", true), (2, "range.set-values", true));
            var lines = result.Stdout.Split('\n', StringSplitOptions.RemoveEmptyEntries);
            Assert.Equal(2, lines.Length);
            for (var index = 0; index < lines.Length; index++)
            {
                using var json = JsonDocument.Parse(lines[index]);
                var item = json.RootElement;
                Assert.Equal(index, item.GetProperty("index").GetInt32());
                Assert.Equal("range.set-values", item.GetProperty("command").GetString());
                Assert.False(item.TryGetProperty("commandSummary", out _));
                Assert.True(item.GetProperty("durationMs").GetInt64() >= 0);
                Assert.True(item.GetProperty("success").GetBoolean());
                Assert.False(item.TryGetProperty("result", out _));
            }
            Assert.Equal(2, requests.Count);
            Assert.All(requests, request =>
            {
                Assert.Equal("session", request.SessionId);
                Assert.Equal("range.set-values", request.Command);
                Assert.Equal("cli-batch", request.Source);
                using var args = JsonDocument.Parse(request.Args!);
                Assert.False(args.RootElement.TryGetProperty("commandSummary", out _));
            });
            Assert.Contains("private-value", requests[0].Args);
        }
        finally
        {
            if (fileInput)
            {
                File.Delete(filePath);
            }
        }
    }

    [Theory]
    [InlineData("validation", false)]
    [InlineData("validation", true)]
    [InlineData("service", false)]
    [InlineData("service", true)]
    [InlineData("negative-result", false)]
    [InlineData("negative-result", true)]
    [InlineData("communication", false)]
    [InlineData("communication", true)]
    [InlineData("disconnect", false)]
    [InlineData("disconnect", true)]
    public async Task Batch_Failures_PreserveDetailsAndStopBehavior(string failure, bool stopOnError)
    {
        var first = failure == "validation"
            ? """{"command":"range.get-values","args":{"sheetName":"Sales"}}"""
            : """{"command":"range.get-values","args":{"sheetName":"Sales","rangeAddress":"A1"}}""";
        var requests = new List<ServiceRequest>();
        var result = await InProcessCliHelper.RunAsync(
            stopOnError ? ["batch", "--session", "session", "--stop-on-error"] : ["batch", "--session", "session"],
            request =>
            {
                requests.Add(request);
                if (request.Command == "diag.ping")
                {
                    return new ServiceResponse { Success = true, Result = """{"success":true}""" };
                }
                return failure switch
                {
                    "communication" => throw new IOException("Synthetic pipe failure"),
                    "negative-result" => new ServiceResponse { Success = true, Result = """{"success":false,"errorMessage":"Synthetic operation failure"}""" },
                    "disconnect" => new ServiceResponse
                    {
                        Success = false,
                        ErrorMessage = "Excel connection failed; completion is not confirmed.",
                        ErrorCategory = "ExcelDisconnected",
                        ExceptionType = "COMException",
                        HResult = "0x800706BE"
                    },
                    _ => new ServiceResponse
                    {
                        Success = false,
                        ErrorMessage = "Synthetic service failure",
                        ErrorCategory = "Synthetic",
                        ExceptionType = "SyntheticException",
                        HResult = "0x800A03EC",
                        InnerError = "Synthetic cause",
                        PartialState = """{"changed":true}"""
                    }
                };
            },
            first + "\n" + """{"command":"diag.ping"}""");

        Assert.Equal(1, result.ExitCode);
        var shouldStop = stopOnError || failure is "communication" or "disconnect";
        var expectedProgress = new List<(int, string, bool)>();
        if (failure != "validation")
            expectedProgress.Add((1, "range.get-values", false));
        if (!shouldStop)
            expectedProgress.Add((2, "diag.ping", true));
        AssertProgress(result.Stderr, 2, expectedProgress.ToArray());
        var lines = result.Stdout.Split('\n', StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(shouldStop ? 1 : 2, lines.Length);
        using var json = JsonDocument.Parse(lines[0]);
        var item = json.RootElement;
        Assert.Equal(0, item.GetProperty("index").GetInt32());
        Assert.Equal("range.get-values", item.GetProperty("command").GetString());
        Assert.False(item.TryGetProperty("commandSummary", out _));
        Assert.False(item.GetProperty("success").GetBoolean());
        var error = item.GetProperty("error");
        Assert.False(string.IsNullOrWhiteSpace(error.GetProperty("message").GetString()));
        if (failure == "service")
        {
            Assert.Equal("Synthetic service failure", error.GetProperty("message").GetString());
            Assert.Equal("Synthetic", error.GetProperty("category").GetString());
            Assert.Equal("SyntheticException", error.GetProperty("exceptionType").GetString());
            Assert.Equal("0x800A03EC", error.GetProperty("hresult").GetString());
            Assert.Equal("Synthetic cause", error.GetProperty("innerError").GetString());
            Assert.True(item.GetProperty("partialState").GetProperty("changed").GetBoolean());
        }
        if (failure == "disconnect")
        {
            Assert.Equal("ExcelDisconnected", error.GetProperty("category").GetString());
            Assert.Equal("COMException", error.GetProperty("exceptionType").GetString());
            Assert.Equal("0x800706BE", error.GetProperty("hresult").GetString());
            Assert.False(item.TryGetProperty("partialState", out _));
        }
        if (failure == "communication")
        {
            Assert.Equal("Communication error: Synthetic pipe failure", error.GetProperty("message").GetString());
            Assert.Equal(nameof(IOException), error.GetProperty("exceptionType").GetString());
            Assert.Equal("unknown", item.GetProperty("partialState").GetProperty("outcome").GetString());
        }
        if (failure == "negative-result")
        {
            Assert.Equal("Synthetic operation failure", error.GetProperty("message").GetString());
            Assert.False(item.TryGetProperty("result", out _));
        }
        Assert.Equal((failure == "validation" ? 0 : 1) + (shouldStop ? 0 : 1), requests.Count);
        if (!shouldStop)
        {
            using var next = JsonDocument.Parse(lines[1]);
            Assert.Equal(1, next.RootElement.GetProperty("index").GetInt32());
            Assert.Equal("diag.ping", next.RootElement.GetProperty("command").GetString());
            Assert.True(next.RootElement.GetProperty("success").GetBoolean());
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Batch_AllInvalid_ReportsIndexesWithoutConnecting(bool stopOnError)
    {
        var result = await InProcessCliHelper.RunAsync(
            stopOnError ? ["batch", "--stop-on-error"] : ["batch"],
            input: """
                {"command":"range.get-values","args":{"sheetName":"Sales"}}
                {"command":"range.get-values","args":{"sheetName":"Forecast"}}
                """);

        Assert.Equal(1, result.ExitCode);
        Assert.Empty(result.Stderr);
        var lines = result.Stdout.Split('\n', StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(stopOnError ? 1 : 2, lines.Length);
        using var first = JsonDocument.Parse(lines[0]);
        Assert.Equal(0, first.RootElement.GetProperty("index").GetInt32());
        Assert.Equal("InvalidInput", first.RootElement.GetProperty("error").GetProperty("category").GetString());
        if (!stopOnError)
        {
            using var second = JsonDocument.Parse(lines[1]);
            Assert.Equal(1, second.RootElement.GetProperty("index").GetInt32());
            Assert.Equal("InvalidInput", second.RootElement.GetProperty("error").GetProperty("category").GetString());
        }
    }

    [Theory]
    [InlineData(@"\uD800", true, false)]
    [InlineData(@"\uDC00", true, false)]
    [InlineData(@"\uD800x", true, false)]
    [InlineData(@"\uD800", false, false)]
    [InlineData(@"\uD800", false, true)]
    [InlineData(@"\uD800", true, true)]
    public async Task Batch_InvalidUnicodeInput_PreservesValidationErrorAndContinuation(
        string escapedName, bool includeFollowingCommand, bool stopOnError)
    {
        var original = await InProcessCliHelper.RunAsync(["batch"], input: """{"command":"nonexistent.action"}""");
        using var originalJson = JsonDocument.Parse(original.Stdout);
        var first = $$$"""{"command":"nonexistent.action","args":{"sheetName":"{{{escapedName}}}"}}""";
        var requests = new List<ServiceRequest>();
        var result = await InProcessCliHelper.RunAsync(
            stopOnError ? ["batch", "--stop-on-error"] : ["batch"],
            request =>
            {
                requests.Add(request);
                return new ServiceResponse { Success = true, Result = """{"success":true}""" };
            },
            includeFollowingCommand ? first + "\n" + """{"command":"diag.ping"}""" : first);

        Assert.Equal(1, result.ExitCode);
        var continued = includeFollowingCommand && !stopOnError;
        AssertProgress(result.Stderr, includeFollowingCommand ? 2 : 1,
            continued ? [(2, "diag.ping", true)] : []);
        var lines = result.Stdout.Split('\n', StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(continued ? 2 : 1, lines.Length);
        using var failed = JsonDocument.Parse(lines[0]);
        Assert.Equal(0, failed.RootElement.GetProperty("index").GetInt32());
        Assert.Equal("nonexistent.action", failed.RootElement.GetProperty("command").GetString());
        Assert.False(failed.RootElement.TryGetProperty("commandSummary", out _));
        Assert.False(failed.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal(originalJson.RootElement.GetProperty("error").GetProperty("message").GetString(),
            failed.RootElement.GetProperty("error").GetProperty("message").GetString());
        Assert.Equal(continued ? 1 : 0, requests.Count);
        if (continued)
        {
            Assert.Equal("diag.ping", requests[0].Command);
            using var next = JsonDocument.Parse(lines[1]);
            Assert.Equal(1, next.RootElement.GetProperty("index").GetInt32());
            Assert.Equal("diag.ping", next.RootElement.GetProperty("command").GetString());
            Assert.True(next.RootElement.GetProperty("success").GetBoolean());
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Batch_LaterValidationFailure_KeepsPriorResultsAndIndexes(bool stopOnError)
    {
        var requests = new List<ServiceRequest>();
        var result = await InProcessCliHelper.RunAsync(
            stopOnError ? ["batch", "--stop-on-error"] : ["batch"],
            request =>
            {
                requests.Add(request);
                return new ServiceResponse { Success = true, Result = """{"success":true}""" };
            },
            """
            {"command":"diag.ping"}
            {"command":"range.get-values","args":{"sheetName":"Sales"}}
            {"command":"diag.ping"}
            """);

        Assert.Equal(1, result.ExitCode);
        AssertProgress(result.Stderr, 3, stopOnError
            ? [(1, "diag.ping", true)]
            : [(1, "diag.ping", true), (3, "diag.ping", true)]);
        Assert.Equal(stopOnError ? 1 : 2, requests.Count);
        Assert.All(requests, request => Assert.Equal("diag.ping", request.Command));
        var lines = result.Stdout.Split('\n', StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(stopOnError ? 2 : 3, lines.Length);
        using var first = JsonDocument.Parse(lines[0]);
        Assert.Equal(0, first.RootElement.GetProperty("index").GetInt32());
        Assert.True(first.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("diag.ping", first.RootElement.GetProperty("command").GetString());
        using var failed = JsonDocument.Parse(lines[1]);
        Assert.Equal(1, failed.RootElement.GetProperty("index").GetInt32());
        Assert.False(failed.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("range.get-values", failed.RootElement.GetProperty("command").GetString());
        Assert.Contains("rangeAddress", failed.RootElement.GetProperty("error").GetProperty("message").GetString());
        if (!stopOnError)
        {
            using var last = JsonDocument.Parse(lines[2]);
            Assert.Equal(2, last.RootElement.GetProperty("index").GetInt32());
            Assert.True(last.RootElement.GetProperty("success").GetBoolean());
            Assert.Equal("diag.ping", last.RootElement.GetProperty("command").GetString());
        }
    }

    private static void AssertProgress(string stderr, int total,
        params (int Index, string Command, bool Success)[] items)
    {
        var expected = items.SelectMany(item => new[]
        {
            $"Batch {item.Index}/{total}: {item.Command} started.",
            $"Batch {item.Index}/{total}: {item.Command} {(item.Success ? "completed" : "failed")}."
        });
        Assert.Equal(expected, stderr.Split(["\r\n", "\n"], StringSplitOptions.RemoveEmptyEntries));
    }
}
