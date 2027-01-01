using System.Diagnostics;
using System.Text;
using System.Text.Json;
using Sbroenne.ExcelMcp.CLI.Infrastructure;
using Sbroenne.ExcelMcp.CLI.Tests.Helpers;
using Sbroenne.ExcelMcp.Service;
using Xunit;
using Xunit.Abstractions;

namespace Sbroenne.ExcelMcp.CLI.Tests.Integration;

/// <summary>
/// Integration tests for the batch CLI command.
/// Tests real CLI parsing, Service dispatch, and NDJSON output without Excel.
/// The in-process tests keep the commit hook independent of child processes.
/// </summary>
[Collection("Service")]
[Trait("Layer", "CLI")]
[Trait("Category", "Integration")]
[Trait("Feature", "Batch")]
[Trait("RequiresExcel", "false")]
[Trait("Speed", "Fast")]
public sealed class BatchCommandTests : IDisposable
{
    private readonly ITestOutputHelper _output;
    private readonly string _tempDir;

    public BatchCommandTests(ITestOutputHelper output)
    {
        _output = output;
        _tempDir = Path.Combine(Path.GetTempPath(), $"BatchTest_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_tempDir);
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, recursive: true); }
        catch { /* best effort */ }
    }

    [Theory]
    [InlineData("latin1")]
    [InlineData("latin1-after-utf8-bom")]
    [InlineData("utf16")]
    [InlineData("utf16be")]
    [InlineData("utf32")]
    [InlineData("utf32be")]
    [InlineData("truncated-utf16")]
    [InlineData("double-bom")]
    [InlineData("utf8-bom")]
    public async Task Batch_FileEncoding_ValidatesBeforeDispatch(string encoding)
    {
        const string input = """[{"command":"session.open","args":{"filePath":"C:/café.xlsx"}}]""";
        static byte[] WithBom(Encoding encoder, string value) =>
            [.. encoder.GetPreamble(), .. encoder.GetBytes(value)];
        byte[] bytes = encoding switch
        {
            "latin1" => Encoding.Latin1.GetBytes(input),
            "latin1-after-utf8-bom" => [.. Encoding.UTF8.GetPreamble(), .. Encoding.Latin1.GetBytes(input)],
            "utf16" => WithBom(Encoding.Unicode, input),
            "utf16be" => WithBom(Encoding.BigEndianUnicode, input),
            "utf32" => WithBom(Encoding.UTF32, input),
            "utf32be" => WithBom(new UTF32Encoding(true, true), input),
            "truncated-utf16" => WithBom(Encoding.Unicode, input)[..^1],
            "double-bom" => [.. Encoding.UTF8.GetPreamble(), .. Encoding.UTF8.GetBytes("\uFEFF" + input)],
            _ => [.. Encoding.UTF8.GetPreamble(), .. Encoding.UTF8.GetBytes(input)]
        };
        var file = Path.Combine(_tempDir, "input.json");
        await File.WriteAllBytesAsync(file, bytes);
        var requests = new List<ServiceRequest>();
        var result = await InProcessCliHelper.RunAsync(["batch", "--input", file], request =>
        {
            requests.Add(request);
            return new ServiceResponse { Success = true, Result = """{"sessionId":"fixture"}""" };
        });

        if (encoding is "utf8-bom" or "utf16" or "utf16be" or "utf32" or "utf32be")
        {
            Assert.Equal(0, result.ExitCode);
            using var args = JsonDocument.Parse(Assert.Single(requests).Args!);
            Assert.Equal("C:/café.xlsx", args.RootElement.GetProperty("filePath").GetString());
            return;
        }

        Assert.Empty(requests);
        Assert.Equal(1, result.ExitCode);
        using var json = JsonDocument.Parse(result.Stdout);
        Assert.Equal("InvalidInput", json.RootElement.GetProperty("error").GetProperty("category").GetString());
        Assert.StartsWith(encoding == "double-bom" ? "Batch input is not valid JSON" : "Invalid batch file encoding.",
            json.RootElement.GetProperty("error").GetProperty("message").GetString());
        Assert.DoesNotContain("caf", result.Stdout);
    }

    [Theory]
    [InlineData("create")]
    [InlineData("update")]
    public async Task Batch_PowerQueryFailure_PreservesDiagnosticsAndPartialState(string action)
    {
        var partialState = JsonSerializer.SerializeToElement(new
        {
            queryName = "Query",
            queryExists = true,
            loadMode = "load-to-table",
            targetSheet = "Actual",
            isLoadedToDataModel = false
        });
        var result = await InProcessCliHelper.RunAsync(["batch", "--session", "session"],
            request =>
            {
                Assert.Equal($"powerquery.{action}", request.Command);
                Assert.Equal("session", request.SessionId);
                return new ServiceResponse
                {
                    Success = false,
                    ErrorMessage = "Query remains after privacy failure",
                    ErrorCategory = "Privacy",
                    ExceptionType = "PowerQueryCommandException",
                    HResult = "0x800A03EC",
                    InnerError = "Original privacy error",
                    PartialState = partialState.GetRawText()
                };
            },
            $$$"""{"command":"powerquery.{{{action}}}","args":{"queryName":"Query","mCode":"error \"Formula.Firewall\""}}""");

        Assert.Equal(1, result.ExitCode);
        Assert.Equal(
            $"Batch 1/1: powerquery.{action} started.{Environment.NewLine}" +
            $"Batch 1/1: powerquery.{action} failed.{Environment.NewLine}",
            result.Stderr);
        using var json = JsonDocument.Parse(result.Stdout);
        var root = json.RootElement;
        Assert.False(root.GetProperty("success").GetBoolean());
        Assert.Equal(partialState.GetRawText(), root.GetProperty("partialState").GetRawText());
        Assert.Equal("Privacy", root.GetProperty("error").GetProperty("category").GetString());
        Assert.Equal("PowerQueryCommandException", root.GetProperty("error").GetProperty("exceptionType").GetString());
        Assert.Equal("0x800A03EC", root.GetProperty("error").GetProperty("hresult").GetString());
        Assert.Equal("Original privacy error", root.GetProperty("error").GetProperty("innerError").GetString());
        Assert.Equal("Query remains after privacy failure", root.GetProperty("error").GetProperty("message").GetString());
    }

    // ============================================
    // SINGLE COMMAND - Basic execution
    // ============================================

    // ============================================
    // MULTIPLE COMMANDS - Sequential execution
    // ============================================

    [Theory]
    [InlineData("session.open", """{"success":true}""", false, null)]
    [InlineData("session.create", """{"success":true,"sessionId":42}""", false, null)]
    [InlineData("session.attach", """{"success":true,"sessionId":" "}""", true, null)]
    [InlineData("session.open", """{"success":true,"sessionId":"already-open"}""", false, "new-session")]
    [InlineData("session.create", """{"sessionId":"opened","workbook_session_id":"other"}""", false, null)]
    [InlineData("session.open", """{"sessionId":"opened","partialState":{"outcome":"unknown"}}""", false, null)]
    public async Task MalformedStartupReply_PreservesEarlierResultsAndStopsBatch(
        string command, string reply, bool explicitDefault, string? conflictingEnvelopeSessionId)
    {
        var commands = JsonSerializer.Serialize(new object[]
        {
            new { command = "sheet.list", sessionId = "already-open" },
            new
            {
                command,
                args = command == "session.attach"
                    ? JsonSerializer.SerializeToElement(new { workbookId = "fixture-workbook" })
                    : JsonSerializer.SerializeToElement(new { filePath = @"C:\fixture.xlsx" })
            },
            conflictingEnvelopeSessionId is null
                ? new { command = "sheet.list", sessionId = "already-open" }
                : new { command = "sheet.list" }
        });
        var sent = new List<string>();
        var result = await InProcessCliHelper.RunAsync(
            explicitDefault ? ["batch", "--session", "default"] : ["batch"],
            request =>
            {
                sent.Add(request.Command);
                return new ServiceResponse
                {
                    Success = true,
                    SessionId = request.Command == command ? conflictingEnvelopeSessionId : null,
                    Result = request.Command == command ? reply : """{"success":true,"sheets":[]}"""
                };
            },
            input: commands);

        Assert.Equal(1, result.ExitCode);
        Assert.Equal(["sheet.list", command], sent);
        var lines = result.Stdout.Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(2, lines.Length);
        using var first = JsonDocument.Parse(lines[0]);
        using var second = JsonDocument.Parse(lines[1]);
        Assert.True(first.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal(0, first.RootElement.GetProperty("index").GetInt32());
        Assert.False(second.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal(1, second.RootElement.GetProperty("index").GetInt32());
        Assert.Equal("InvalidResponse", second.RootElement.GetProperty("error").GetProperty("category").GetString());
        Assert.Equal("unknown", second.RootElement.GetProperty("partialState").GetProperty("outcome").GetString());
    }

    [Fact]
    public async Task Batch_BlockedLaterCommand_AlreadyFlushedEarlierResultAndCurrentProgress()
    {
        using var output = new FlushRecordingWriter();
        using var error = new FlushRecordingWriter();
        var client = new DeferredBatchClient();
        var runtime = new CliCommandRuntime(client,
            new StringReader("""[{"command":"diag.ping"},{"command":"diag.echo","args":{"message":"later"}}]"""),
            output, error, isOutputRedirected: true);
        var execution = Program.RunAsync(["--quiet", "batch"], runtime);
        try
        {
            await client.SecondStarted.Task.WaitAsync(TimeSpan.FromSeconds(5));
            Assert.False(execution.IsCompleted);
            Assert.Equal(1, output.Flushes);
            Assert.Equal(2, error.Flushes);
            using var first = JsonDocument.Parse(output.ToString());
            Assert.True(first.RootElement.GetProperty("success").GetBoolean());
            Assert.Equal(0, first.RootElement.GetProperty("index").GetInt32());
            Assert.Equal(
                $"Batch 1/2: diag.ping started.{Environment.NewLine}" +
                $"Batch 1/2: diag.ping completed.{Environment.NewLine}" +
                $"Batch 2/2: diag.echo started.{Environment.NewLine}", error.ToString());
        }
        finally
        {
            client.Finish.TrySetResult(new ServiceResponse { Success = true, Result = """{"message":"later"}""" });
            Assert.Equal(0, await execution.WaitAsync(TimeSpan.FromSeconds(5)));
        }
        Assert.Equal(2, output.Flushes);
        var lines = output.ToString().Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(2, lines.Length);
        using var last = JsonDocument.Parse(lines[1]);
        Assert.Equal(1, last.RootElement.GetProperty("index").GetInt32());
        Assert.Equal("later", last.RootElement.GetProperty("data").GetProperty("message").GetString());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Batch_CanceledBeforeNextDispatch_ReportsOnlyTheFirstResult(bool cancelDuringProgress)
    {
        using var cancellation = new CancellationTokenSource();
        using var output = new FlushRecordingWriter(_ =>
        {
            if (!cancelDuringProgress)
                cancellation.Cancel();
        });
        using var error = new FlushRecordingWriter(count =>
        {
            if (cancelDuringProgress && count == 2)
                cancellation.Cancel();
        });
        var client = new DeferredBatchClient();
        client.Finish.SetResult(new ServiceResponse { Success = true, Result = """{"message":"later"}""" });
        var runtime = new CliCommandRuntime(client,
            new StringReader("""[{"command":"diag.ping"},{"command":"diag.echo","args":{"message":"later"}}]"""),
            output, error, isOutputRedirected: true);

        var exitCode = await Program.RunAsync(["--quiet", "batch"], runtime, cancellationToken: cancellation.Token);

        Assert.False(client.SecondStarted.Task.IsCompleted);
        Assert.Equal(1, exitCode);
        Assert.Equal(1, output.Flushes);
        using var first = JsonDocument.Parse(output.ToString());
        Assert.True(first.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal(0, first.RootElement.GetProperty("index").GetInt32());
        Assert.Equal(
            $"Batch 1/2: diag.ping started.{Environment.NewLine}" +
            $"Batch 1/2: diag.ping completed.{Environment.NewLine}" +
            (cancelDuringProgress ? $"Batch 2/2: diag.echo started.{Environment.NewLine}" : string.Empty) +
            $"Batch canceled before command 2/2 was sent.{Environment.NewLine}", error.ToString());
    }

    [Fact]
    public async Task Batch_CanceledInFlight_ReportsUnknownCompletionAndStopsTheBatch()
    {
        using var cancellation = new CancellationTokenSource();
        using var output = new FlushRecordingWriter();
        using var error = new StringWriter();
        var client = new DeferredBatchClient();
        var runtime = new CliCommandRuntime(client,
            new StringReader("""[{"command":"diag.ping"},{"command":"diag.echo","args":{"message":"later"}},{"command":"diag.ping"}]"""),
            output, error, isOutputRedirected: true);
        var execution = Program.RunAsync(["--quiet", "batch"], runtime, cancellationToken: cancellation.Token);

        try
        {
            await client.SecondStarted.Task.WaitAsync(TimeSpan.FromSeconds(5));
            cancellation.Cancel();

            Assert.Equal(1, await execution.WaitAsync(TimeSpan.FromSeconds(5)));
            Assert.Equal(2, output.Flushes);
            var lines = output.ToString().Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries);
            Assert.Equal(2, lines.Length);
            using var first = JsonDocument.Parse(lines[0]);
            Assert.True(first.RootElement.GetProperty("success").GetBoolean());
            using var second = JsonDocument.Parse(lines[1]);
            Assert.Equal(1, second.RootElement.GetProperty("index").GetInt32());
            Assert.False(second.RootElement.GetProperty("success").GetBoolean());
            Assert.Equal("Cancelled", second.RootElement.GetProperty("error").GetProperty("category").GetString());
            Assert.Equal("unknown", second.RootElement.GetProperty("partialState").GetProperty("outcome").GetString());
            Assert.DoesNotContain("Batch 3/3", error.ToString());
        }
        finally
        {
            client.Finish.TrySetResult(new ServiceResponse { Success = true, Result = """{"message":"later"}""" });
            await execution.WaitAsync(TimeSpan.FromSeconds(5));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Batch_DaemonConnectionFailure_ReturnsIndexedUnsentResults(bool stopOnError)
    {
        using var output = new FlushRecordingWriter();
        using var error = new StringWriter();
        var client = new StartupFailingBatchClient(_ =>
            Task.FromException<ICliRequestClient>(new TimeoutException("Test daemon startup did not complete.")));
        var runtime = new CliCommandRuntime(client,
            new StringReader("""
                [
                    {"command":"diag.ping"},
                    {"command":"session.list"},
                    {"command":"diag.echo","args":{"message":"unsent"}}
                ]
                """),
            output, error, isOutputRedirected: true, daemonConnection: client);
        string[] args = stopOnError ? ["--quiet", "batch", "--stop-on-error"] : ["--quiet", "batch"];

        var exitCode = await Program.RunAsync(args, runtime);

        Assert.Equal(1, exitCode);
        Assert.Equal(1, client.ConnectAttempts);
        var lines = output.ToString().Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries);
        var expectedCount = stopOnError ? 1 : 3;
        Assert.Equal(expectedCount, lines.Length);
        Assert.Equal(expectedCount, output.Flushes);
        var expectedProgress = $"Batch 1/3: diag.ping failed.{Environment.NewLine}";
        if (!stopOnError)
        {
            expectedProgress += $"Batch 2/3: session.list started.{Environment.NewLine}" +
                $"Batch 2/3: session.list completed.{Environment.NewLine}" +
                $"Batch 3/3: diag.echo failed.{Environment.NewLine}";
        }
        Assert.Equal(expectedProgress, error.ToString());

        (int Index, string Command)[] unsentCommands = stopOnError ? [(0, "diag.ping")]
            : [(0, "diag.ping"), (2, "diag.echo")];
        foreach (var (index, command) in unsentCommands)
        {
            using var json = JsonDocument.Parse(lines[index]);
            var item = json.RootElement;
            Assert.Equal(index, item.GetProperty("index").GetInt32());
            Assert.Equal(command, item.GetProperty("command").GetString());
            Assert.False(item.GetProperty("success").GetBoolean());
            var failure = item.GetProperty("error");
            Assert.Equal("Timeout", failure.GetProperty("category").GetString());
            Assert.Equal(nameof(TimeoutException), failure.GetProperty("exceptionType").GetString());
            Assert.Contains("Test daemon startup did not complete.", failure.GetProperty("message").GetString());
            Assert.Equal("not-dispatched", item.GetProperty("partialState").GetProperty("outcome").GetString());
        }

        Assert.Equal(stopOnError ? 0 : 1, client.ControlRequests);
        if (!stopOnError)
        {
            using var json = JsonDocument.Parse(lines[1]);
            var diagnostic = json.RootElement;
            Assert.Equal(1, diagnostic.GetProperty("index").GetInt32());
            Assert.Equal("session.list", diagnostic.GetProperty("command").GetString());
            Assert.True(diagnostic.GetProperty("success").GetBoolean());
            Assert.Equal("running", diagnostic.GetProperty("data").GetProperty("daemonState").GetString());
        }
    }

    [Fact]
    public async Task Batch_CanceledDuringDaemonConnection_ReportsNoDispatchedEntries()
    {
        using var cancellation = new CancellationTokenSource();
        using var output = new StringWriter();
        using var error = new StringWriter();
        var pending = new TaskCompletionSource<ICliRequestClient>(TaskCreationOptions.RunContinuationsAsynchronously);
        var started = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var client = new StartupFailingBatchClient(token =>
        {
            started.TrySetResult();
            return pending.Task.WaitAsync(token);
        });
        var runtime = new CliCommandRuntime(client,
            new StringReader("""[{"command":"diag.ping"},{"command":"session.list"}]"""),
            output, error, isOutputRedirected: true, daemonConnection: client);
        var execution = Program.RunAsync(["--quiet", "batch"], runtime, cancellationToken: cancellation.Token);

        try
        {
            await started.Task.WaitAsync(TimeSpan.FromSeconds(5));
        }
        finally
        {
            cancellation.Cancel();
        }

        Assert.Equal(1, await execution.WaitAsync(TimeSpan.FromSeconds(5)));
        Assert.Equal(1, client.ConnectAttempts);
        Assert.Equal(0, client.ControlRequests);
        Assert.Empty(output.ToString());
        Assert.Equal($"Batch canceled before command 1/2 was sent.{Environment.NewLine}", error.ToString());
    }

    [Theory]
    [InlineData("Service.Status", "service.status")]
    [InlineData("service.ping", "service.ping")]
    [InlineData("service.shutdown", "service.shutdown")]
    public async Task Batch_ServiceControlCommand_DoesNotStartAnUnavailableDaemon(string inputCommand, string command)
    {
        using var output = new FlushRecordingWriter();
        using var error = new StringWriter();
        var client = new StartupFailingBatchClient(
            _ => Task.FromException<ICliRequestClient>(new InvalidOperationException("The batch tried to start the daemon.")),
            request =>
            {
                Assert.Equal(command, request.Command);
                return new ServiceResponse
                {
                    Command = request.Command,
                    ErrorCategory = "ServiceUnavailable",
                    ErrorMessage = "The daemon is unavailable."
                };
            });
        var runtime = new CliCommandRuntime(client,
            new StringReader($$"""{"command":"{{inputCommand}}"}"""),
            output, error, isOutputRedirected: true, daemonConnection: client);

        var exitCode = await Program.RunAsync(["--quiet", "batch"], runtime);

        Assert.Equal(1, exitCode);
        Assert.Equal(0, client.ConnectAttempts);
        Assert.Equal(1, client.ControlRequests);
        Assert.Equal(1, output.Flushes);
        using var json = JsonDocument.Parse(output.ToString());
        var item = json.RootElement;
        Assert.Equal(0, item.GetProperty("index").GetInt32());
        Assert.Equal(inputCommand, item.GetProperty("command").GetString());
        Assert.False(item.GetProperty("success").GetBoolean());
        Assert.Equal("ServiceUnavailable", item.GetProperty("error").GetProperty("category").GetString());
    }

    [Theory]
    [InlineData("service.status", false, true)]
    [InlineData("service.ping", false, true)]
    [InlineData("service.status", true, false)]
    [InlineData("service.ping", true, false)]
    [InlineData("service.shutdown", false, false)]
    [InlineData("service.status", false, true, true)]
    [InlineData("service.ping", false, true, true)]
    [InlineData("service.status", true, false, true)]
    [InlineData("service.shutdown", false, false, true)]
    public async Task Batch_ServiceControlTimeout_AllowsNextCommandOnlyAfterStatusOrPingWithoutStopOnError(
        string command, bool stopOnError, bool continues, bool stream = false)
    {
        using var output = new FlushRecordingWriter();
        using var error = new StringWriter();
        var workbook = new InProcessCliHelper.RecordingClientFactory(
            [new ServiceResponse { Success = true, Result = """{"sheets":[]}""" }]);
        var client = new StartupFailingBatchClient(
            workbook.ConnectAsync,
            request =>
            {
                Assert.Equal(command, request.Command);
                return new ServiceResponse
                {
                    Command = request.Command,
                    ErrorCategory = "Timeout",
                    ErrorMessage = "The daemon did not respond.",
                    PartialState = stream ? """{"outcome":"unknown"}""" : null
                };
            });
        var input = $$"""
            {"command":"{{command}}"}
            {"command":"sheet.list","sessionId":"fixture"}
            """;
        var runtime = new CliCommandRuntime(client, new StringReader(input),
            output, error, isOutputRedirected: true, daemonConnection: client);
        string[] args = stopOnError ? ["--quiet", "batch", "--stop-on-error"] : ["--quiet", "batch"];
        if (stream)
            args = [.. args, "--stream"];

        Assert.Equal(1, await Program.RunAsync(args, runtime));

        Assert.Equal(1, client.ControlRequests);
        Assert.Equal(continues ? 1 : 0, client.ConnectAttempts);
        if (continues)
        {
            var sent = Assert.Single(workbook.Requests);
            Assert.Equal("sheet.list", sent.Command);
            Assert.Equal("fixture", sent.SessionId);
        }
        else
            Assert.Empty(workbook.Requests);
        var lines = output.ToString().Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(continues ? 2 : 1, lines.Length);
        Assert.Equal(lines.Length, output.Flushes);
        using var first = JsonDocument.Parse(lines[0]);
        Assert.False(first.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("Timeout", first.RootElement.GetProperty("error").GetProperty("category").GetString());
        if (continues)
        {
            using var second = JsonDocument.Parse(lines[1]);
            Assert.Equal(1, second.RootElement.GetProperty("index").GetInt32());
            Assert.Equal("sheet.list", second.RootElement.GetProperty("command").GetString());
            Assert.True(second.RootElement.GetProperty("success").GetBoolean());
        }
    }

    [Theory]
    [InlineData("service.status", "{}")]
    [InlineData("service.status", """{"running":true,"processId":12,"sessionCount":-1,"startTime":"2026-01-01T00:00:00Z"}""")]
    [InlineData("session.list", """{"message":"control"}""")]
    [InlineData("session.list", """{"count":1,"sessions":[]}""")]
    public async Task Batch_InvalidControlResult_StopsBeforeNextCommandWhenRequested(string command, string payload)
    {
        using var output = new FlushRecordingWriter();
        var client = new StartupFailingBatchClient(
            _ => Task.FromResult<ICliRequestClient>(new DeferredBatchClient()),
            _ => new ServiceResponse { Success = true, Result = payload });
        var runtime = new CliCommandRuntime(client,
            new StringReader($$"""[{"command":"{{command}}"},{"command":"diag.ping"}]"""),
            output, new StringWriter(), isOutputRedirected: true, daemonConnection: client);

        Assert.Equal(1, await Program.RunAsync(["--quiet", "batch", "--stop-on-error"], runtime));
        Assert.Equal(1, client.ControlRequests);
        Assert.Equal(0, client.ConnectAttempts);
        using var item = JsonDocument.Parse(output.ToString());
        Assert.False(item.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("InvalidResponse", item.RootElement.GetProperty("error").GetProperty("category").GetString());
    }

    [Theory]
    [InlineData(false, "--session")]
    [InlineData(true, "-s")]
    public async Task Batch_BlankSessionDefault_IsRejectedBeforeRouting(bool stream, string option)
    {
        using var output = new StringWriter();
        using var error = new StringWriter();
        var client = new StartupFailingBatchClient(
            _ => throw new InvalidOperationException("Unexpected startup"),
            _ => throw new InvalidOperationException("Unexpected control request"));
        const string entry = """{"command":"session.open","args":{"filePath":"C:\\Temp\\Demo.xlsx"}}""";
        using var input = new StringReader(stream ? entry : $"[{entry}]");
        var runtime = new CliCommandRuntime(client, input, output, error, isOutputRedirected: true, daemonConnection: client);
        string[] args = stream ? ["--quiet", "batch", "--stream", option, " "] : ["--quiet", "batch", option, " "];

        Assert.Equal(1, await Program.RunAsync(args, runtime));
        Assert.Equal(0, client.ControlRequests);
        Assert.Equal(0, client.ConnectAttempts);
        using var result = JsonDocument.Parse(output.ToString());
        Assert.False(result.RootElement.GetProperty("success").GetBoolean());
        var failure = result.RootElement.GetProperty("error");
        Assert.Equal("InvalidInput", failure.GetProperty("category").GetString());
        Assert.Contains("--session", failure.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false, "session.list", "")]
    [InlineData(true, "session.list", " ")]
    [InlineData(false, "session.open", " ")]
    [InlineData(true, "session.open", "")]
    public async Task Batch_BlankSessionOverride_IsRejectedBeforeRouting(bool stream, string command, string sessionId)
    {
        using var output = new FlushRecordingWriter();
        using var error = new StringWriter();
        var client = new StartupFailingBatchClient(
            _ => throw new InvalidOperationException("Unexpected startup"),
            _ => throw new InvalidOperationException("Unexpected control request"));
        var args = command == "session.open" ? """{"filePath":"C:\\Temp\\Demo.xlsx"}""" : "{}";
        var entry = $$$"""{"command":"{{{command}}}","sessionId":"{{{sessionId}}}","args":{{{args}}}}""";
        using var input = new StringReader(stream ? entry : $"[{entry}]");
        var runtime = new CliCommandRuntime(client, input, output, error, isOutputRedirected: true, daemonConnection: client);

        Assert.Equal(1, await Program.RunAsync(stream ? ["--quiet", "batch", "--stream"] : ["--quiet", "batch"], runtime));
        Assert.Equal(0, client.ControlRequests);
        Assert.Equal(0, client.ConnectAttempts);
        using var item = JsonDocument.Parse(output.ToString());
        Assert.False(item.RootElement.GetProperty("success").GetBoolean());
        var failure = item.RootElement.GetProperty("error");
        Assert.Equal("InvalidInput", failure.GetProperty("category").GetString());
        Assert.Contains("sessionId", failure.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("service.status", "{}")]
    [InlineData("service.ping", "{}")]
    [InlineData("service.shutdown", "{}")]
    [InlineData("session.list", "{}")]
    [InlineData("session.operation-result", """{"operationId":"3e5b3e78-5c0b-4867-be55-e394d00203b0"}""")]
    [InlineData("session.operation-result", """{"operationId":"3e5b3e78-5c0b-4867-be55-e394d00203b0","originalControllerId":"c4ceb237-61a9-4cca-bb0b-f1570097d209"}""")]
    [InlineData("session.process-diagnostics", """{"includeWindows":true}""")]
    public async Task Batch_ControlAfterOrdinaryWork_KeepsBoundedControlRoute(string command, string commandArgs)
    {
        using var output = new FlushRecordingWriter();
        using var error = new StringWriter();
        var ordinaryClient = new DeferredBatchClient();
        ordinaryClient.Finish.SetResult(new ServiceResponse
        {
            Success = true,
            Result = """{"message":"ordinary"}"""
        });
        var client = new StartupFailingBatchClient(
            _ => Task.FromResult<ICliRequestClient>(ordinaryClient),
            request =>
            {
                Assert.Equal(command, request.Command);
                Assert.Equal(commandArgs, request.Args);
                return new ServiceResponse
                {
                    Success = true,
                    Result = request.Command switch
                    {
                        "service.status" => """{"message":"control","running":true,"processId":12,"sessionCount":0,"startTime":"2026-01-01T00:00:00Z"}""",
                        "session.list" => """{"message":"control","count":0,"sessions":[]}""",
                        _ => """{"message":"control"}"""
                    }
                };
            });
        var runtime = new CliCommandRuntime(client,
            new StringReader($$$"""[{"command":"diag.ping"},{"command":"{{{command}}}","sessionId":"target","args":{{{commandArgs}}}}]"""),
            output, error, isOutputRedirected: true, daemonConnection: client);

        Assert.Equal(0, await Program.RunAsync(["--quiet", "batch"], runtime));

        Assert.Equal(1, client.ConnectAttempts);
        Assert.Equal(1, client.ControlRequests);
        Assert.False(ordinaryClient.SecondStarted.Task.IsCompleted);
        Assert.Equal(2, output.Flushes);
        var lines = output.ToString().Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(2, lines.Length);
        using var first = JsonDocument.Parse(lines[0]);
        using var second = JsonDocument.Parse(lines[1]);
        Assert.Equal("pong", first.RootElement.GetProperty("data").GetProperty("message").GetString());
        Assert.Equal("control", second.RootElement.GetProperty("data").GetProperty("message").GetString());
    }

    private sealed class StartupFailingBatchClient(
        Func<CancellationToken, Task<ICliRequestClient>> connect,
        Func<ServiceRequest, ServiceResponse>? controlResponse = null)
        : ICliRequestClientFactory, ICliDaemonConnection
    {
        internal int ConnectAttempts { get; private set; }
        internal int ControlRequests { get; private set; }

        public Task<ICliRequestClient> ConnectAsync(CancellationToken cancellationToken)
        {
            ConnectAttempts++;
            return connect(cancellationToken);
        }

        public DaemonConnectionPolicy.DaemonObservation Observe(string pipeName) =>
            new(DaemonRunning: true, StartupInProgress: false);

        public Task<ServiceResponse> SendControlRequestAsync(
            string pipeName,
            ServiceRequest request,
            CancellationToken cancellationToken,
            TimeSpan timeout)
        {
            ControlRequests++;
            Assert.Equal(DaemonConnectionPolicy.ControlTimeout, timeout);
            if (controlResponse is not null)
                return Task.FromResult(controlResponse(request));
            Assert.Equal("session.list", request.Command);
            return Task.FromResult(new ServiceResponse { Success = true, Result = """{"sessions":[],"count":0}""" });
        }

        public DaemonConnectionPolicy.DaemonFailureState ResolveFailureState(
            string pipeName, ServiceResponse response) => new(DaemonConnectionPolicy.RunningState, true);
    }

    private sealed class FlushRecordingWriter(Action<int>? onFlush = null) : StringWriter
    {
        internal int Flushes { get; private set; }

        public override Task FlushAsync(CancellationToken cancellationToken)
        {
            Flushes++;
            onFlush?.Invoke(Flushes);
            return base.FlushAsync(cancellationToken);
        }
    }

    private sealed class DeferredBatchClient : ICliRequestClientFactory, ICliRequestClient
    {
        internal TaskCompletionSource SecondStarted { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        internal TaskCompletionSource<ServiceResponse> Finish { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private int _calls;

        public Task<ICliRequestClient> ConnectAsync(CancellationToken cancellationToken) =>
            Task.FromResult<ICliRequestClient>(this);

        public Task<ServiceResponse> SendAsync(ServiceRequest request, CancellationToken cancellationToken)
        {
            if (++_calls == 1)
                return Task.FromResult(new ServiceResponse { Success = true, Result = """{"message":"pong"}""" });
            SecondStarted.SetResult();
            return Finish.Task.WaitAsync(cancellationToken);
        }

        public void Dispose() { }
    }

    [Fact]
    public async Task Batch_MultipleCommands_ExecutesAllSequentially()
    {
        var inputFile = WriteBatchFile("""
            [
              {"command": "diag.ping"},
              {"command": "diag.echo", "args": {"message": "hello"}},
              {"command": "diag.echo", "args": {"message": "world"}}
            ]
            """);

        var results = await RunBatchAsync($"batch --input \"{inputFile}\"");

        Assert.Equal(3, results.Count);

        // All should succeed
        Assert.All(results, r => Assert.True(r.GetProperty("success").GetBoolean()));

        // Indices should be sequential
        Assert.Equal(0, results[0].GetProperty("index").GetInt32());
        Assert.Equal(1, results[1].GetProperty("index").GetInt32());
        Assert.Equal(2, results[2].GetProperty("index").GetInt32());

        // Verify echo results
        Assert.Equal("hello", results[1].GetProperty("data").GetProperty("message").GetString());
        Assert.Equal("world", results[2].GetProperty("data").GetProperty("message").GetString());
    }

    // ============================================
    // ERROR HANDLING - Continue on error (default)
    // ============================================

    [Fact]
    public async Task Batch_CommandFails_ContinuesRemainingByDefault()
    {
        var inputFile = WriteBatchFile("""
            [
              {"command": "diag.ping"},
              {"command": "nonexistent.action"},
              {"command": "diag.ping"}
            ]
            """);

        var results = await RunBatchAsync($"batch --input \"{inputFile}\"");

        Assert.Equal(3, results.Count);
        Assert.True(results[0].GetProperty("success").GetBoolean());
        Assert.False(results[1].GetProperty("success").GetBoolean()); // invalid command fails
        Assert.True(results[2].GetProperty("success").GetBoolean()); // should still execute
    }

    // ============================================
    // ERROR HANDLING - Stop on error
    // ============================================

    [Fact]
    public async Task Batch_StopOnError_StopsAfterFirstFailure()
    {
        var inputFile = WriteBatchFile("""
            [
              {"command": "diag.ping"},
              {"command": "nonexistent.action"},
              {"command": "diag.ping"}
            ]
            """);

        var results = await RunBatchAsync($"batch --input \"{inputFile}\" --stop-on-error");

        Assert.Equal(2, results.Count); // Only 2 results — stopped after failure
        Assert.True(results[0].GetProperty("success").GetBoolean());
        Assert.False(results[1].GetProperty("success").GetBoolean());
    }

    // ============================================
    // INPUT VALIDATION
    // ============================================

    [Fact]
    public async Task Batch_EmptyArray_ReturnsError()
    {
        var inputFile = WriteBatchFile("[]");

        var result = await InProcessCliHelper.RunWithServiceAsync($"batch --input \"{inputFile}\"");
        _output.WriteLine($"Exit: {result.ExitCode}, Stderr: {result.Stderr}");

        Assert.Equal(1, result.ExitCode);
    }

    [Fact]
    public async Task Batch_MissingCommandField_ReturnsError()
    {
        var inputFile = WriteBatchFile("""
            [
              {"args": {"message": "no command field"}}
            ]
            """);

        var result = await InProcessCliHelper.RunWithServiceAsync($"batch --input \"{inputFile}\"");
        _output.WriteLine($"Exit: {result.ExitCode}, Stdout: {result.Stdout}");

        Assert.Equal(1, result.ExitCode);
    }

    [Fact]
    public async Task Batch_FileNotFound_ReturnsError()
    {
        var result = await InProcessCliHelper.RunWithServiceAsync("batch --input \"nonexistent.json\"");
        _output.WriteLine($"Exit: {result.ExitCode}, Stderr: {result.Stderr}");

        Assert.Equal(1, result.ExitCode);
    }

    // ============================================
    // NDJSON FORMAT - Output structure
    // ============================================

    [Fact]
    public async Task Batch_OutputIsValidNdjson_OneLinePerCommand()
    {
        var inputFile = WriteBatchFile("""
            [
              {"command": "diag.ping"},
              {"command": "diag.echo", "args": {"message": "test"}}
            ]
            """);

        var result = await InProcessCliHelper.RunWithServiceAsync($"batch --input \"{inputFile}\"");
        _output.WriteLine(result.Stdout);

        Assert.Equal(0, result.ExitCode);

        // Each non-empty line should be valid JSON
        var lines = result.Stdout.Split('\n', StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(2, lines.Length);

        foreach (var line in lines)
        {
            var json = JsonDocument.Parse(line.Trim());
            Assert.True(json.RootElement.TryGetProperty("index", out _));
            Assert.True(json.RootElement.TryGetProperty("command", out _));
            Assert.True(json.RootElement.TryGetProperty("success", out _));
        }
    }

    [Fact]
    public async Task Batch_SuccessResult_HasNoErrorMessageField()
    {
        var inputFile = WriteBatchFile("""
            [
              {"command": "diag.ping"}
            ]
            """);

        var results = await RunBatchAsync($"batch --input \"{inputFile}\"");

        Assert.Single(results);
        Assert.True(results[0].GetProperty("success").GetBoolean());
        // Error message should be absent (JsonIgnoreCondition.WhenWritingNull).
        Assert.False(results[0].TryGetProperty("errorMessage", out _),
            "Success result should not contain 'errorMessage' field");
        Assert.False(results[0].TryGetProperty("partialState", out _));
        Assert.False(results[0].TryGetProperty("errorCategory", out _));
    }

    [Fact]
    public async Task Batch_ErrorResult_HasStructuredErrorWithoutOldMessageField()
    {
        var inputFile = WriteBatchFile("""
            [
              {"command": "nonexistent.action"}
            ]
            """);

        var results = await RunBatchAsync($"batch --input \"{inputFile}\"");

        Assert.Single(results);
        Assert.False(results[0].GetProperty("success").GetBoolean());
        Assert.True(results[0].GetProperty("error").TryGetProperty("message", out var errorMessage));
        Assert.False(string.IsNullOrWhiteSpace(errorMessage.GetString()));
        Assert.False(results[0].TryGetProperty("errorMessage", out _));
        Assert.False(results[0].TryGetProperty("partialState", out _));
    }

    // ============================================
    // NDJSON INPUT FORMAT
    // ============================================

    [Fact]
    public async Task Batch_NdjsonInputFormat_ParsesCorrectly()
    {
        // NDJSON: one command per line (no array wrapper)
        var inputFile = WriteBatchFile(
            """{"command": "diag.ping"}""" + "\n" +
            """{"command": "diag.echo", "args": {"message": "ndjson"}}""");

        var results = await RunBatchAsync($"batch --input \"{inputFile}\"");

        Assert.Equal(2, results.Count);
        Assert.True(results[0].GetProperty("success").GetBoolean());
        Assert.Equal("ndjson", results[1].GetProperty("data").GetProperty("message").GetString());
    }

    // ============================================
    // EXIT CODE
    // ============================================

    [Fact]
    public async Task Batch_AllSucceed_ExitCodeZero()
    {
        var inputFile = WriteBatchFile("""
            [
              {"command": "diag.ping"},
              {"command": "diag.echo", "args": {"message": "test"}}
            ]
            """);

        var result = await InProcessCliHelper.RunWithServiceAsync($"batch --input \"{inputFile}\"");
        Assert.Equal(0, result.ExitCode);
    }

    [Fact]
    public async Task Batch_AnyFails_ExitCodeOne()
    {
        var inputFile = WriteBatchFile("""
            [
              {"command": "diag.ping"},
              {"command": "nonexistent.action"}
            ]
            """);

        var result = await InProcessCliHelper.RunWithServiceAsync($"batch --input \"{inputFile}\"");
        Assert.Equal(1, result.ExitCode);
    }

    // ============================================
    // Helpers
    // ============================================

    private string WriteBatchFile(string content)
    {
        var path = Path.Combine(_tempDir, $"batch_{Guid.NewGuid():N}.json");
        File.WriteAllText(path, content);
        return path;
    }

    /// <summary>
    /// Runs a batch command and parses the NDJSON output into a list of JsonElements.
    /// </summary>
    private async Task<List<JsonElement>> RunBatchAsync(
        string args)
    {
        var result = await InProcessCliHelper.RunWithServiceAsync(args);
        _output.WriteLine($"Exit: {result.ExitCode}");
        _output.WriteLine($"Stdout: {result.Stdout}");
        if (!string.IsNullOrEmpty(result.Stderr))
            _output.WriteLine($"Stderr: {result.Stderr}");

        var results = new List<JsonElement>();
        foreach (var line in result.Stdout.Split('\n', StringSplitOptions.RemoveEmptyEntries))
        {
            var trimmed = line.Trim();
            if (string.IsNullOrEmpty(trimmed)) continue;

            try
            {
                using var doc = JsonDocument.Parse(trimmed);
                results.Add(doc.RootElement.Clone());
            }
            catch (JsonException)
            {
                _output.WriteLine($"Non-JSON line: {trimmed}");
            }
        }

        return results;
    }
}

[Trait("Layer", "CLI")]
[Trait("Category", "Integration")]
[Trait("Feature", "Batch")]
[Trait("RequiresExcel", "false")]
[Trait("AdapterTestKind", "System")]
[Trait("Speed", "Medium")]
[Collection("Service")]
public sealed class BatchProcessSmokeTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Batch_RedirectedUtf8_PreservesUnicodeBeforeDispatch(bool bom)
    {
        const string command = "diag.unknown-Łódź-試験";
        var result = await RunRedirectedBatchAsync(new UTF8Encoding(encoderShouldEmitUTF8Identifier: bom),
            $$"""{"command":"{{command}}"}""");
        Assert.Equal(1, result.ExitCode);
        using var json = JsonDocument.Parse(result.Stdout);
        Assert.Equal(command, json.RootElement.GetProperty("command").GetString());
        Assert.Equal("InvalidInput", json.RootElement.GetProperty("error").GetProperty("category").GetString());
    }

    [Fact]
    public async Task Batch_RedirectedNonUtf8_RejectsInputWithoutEchoingIt()
    {
        var result = await RunRedirectedBatchAsync(Encoding.Latin1,
            """{"command":"diag.unknown-café"}""");
        Assert.Equal(1, result.ExitCode);
        using var json = JsonDocument.Parse(result.Stdout);
        var error = json.RootElement.GetProperty("error");
        Assert.Equal("InvalidInput", error.GetProperty("category").GetString());
        Assert.StartsWith("Batch input must be UTF-8.", error.GetProperty("message").GetString());
        Assert.DoesNotContain("caf", result.Stdout);
        Assert.Empty(result.Stderr);
    }

    private static Task<CliResult> RunRedirectedBatchAsync(Encoding encoding, string input)
    {
        var startInfo = new ProcessStartInfo(CliProcessHelper.GetExePath())
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            StandardInputEncoding = encoding
        };
        startInfo.ArgumentList.Add("-q");
        startInfo.ArgumentList.Add("batch");
        startInfo.Environment["EXCELMCP_TELEMETRY_MODE"] = "off";

        return CliProcessHelper.RunProcessAsync(startInfo, "batch encoding validation",
            15000, environmentVariables: null, standardInput: input);
    }

    [Fact]
    public async Task Batch_SinglePingCommand_ReturnsSuccess()
    {
        var inputFile = Path.Combine(Path.GetTempPath(), $"BatchProcessSmoke_{Guid.NewGuid():N}.json");
        await File.WriteAllTextAsync(inputFile, """
            [
              {"command": "diag.ping"}
            ]
            """);

        try
        {
            var result = await CliProcessHelper.RunAsync($"batch --input \"{inputFile}\"");
            Assert.Equal(0, result.ExitCode);
            using var json = JsonDocument.Parse(result.Stdout.Trim());
            Assert.Equal(0, json.RootElement.GetProperty("index").GetInt32());
            Assert.Equal("diag.ping", json.RootElement.GetProperty("command").GetString());
            Assert.True(json.RootElement.GetProperty("success").GetBoolean());
        }
        finally
        {
            File.Delete(inputFile);
        }
    }
}
