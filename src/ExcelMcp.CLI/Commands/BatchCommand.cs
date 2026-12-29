using System.ComponentModel;
using System.Diagnostics;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using Sbroenne.ExcelMcp.CLI.Infrastructure;
using Sbroenne.ExcelMcp.CLI.Telemetry;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;
using Sbroenne.ExcelMcp.Generated;
using Sbroenne.ExcelMcp.Service;
using Spectre.Console.Cli;

namespace Sbroenne.ExcelMcp.CLI.Commands;

/// <summary>
/// Executes multiple CLI commands in a single process launch.
/// Reads commands from a JSON file (array) or stdin (NDJSON), sends each
/// to the daemon sequentially, and outputs NDJSON results (one per line).
///
/// Session auto-capture: if a session.open/create succeeds and no --session
/// was provided, the returned sessionId becomes the default for subsequent commands.
/// </summary>
internal sealed class BatchCommand : AsyncCommand<BatchCommand.Settings>
{
    // StreamReader auto-detection silently enables replacement fallback. Keep legacy
    // BOM-marked files readable, but reject malformed bytes before dispatch.
    internal static StreamReader OpenInput(Stream stream)
    {
        Encoding encoding = new UTF8Encoding(true, true);
        if (stream is FileStream { CanSeek: true } file)
        {
            Span<byte> prefix = stackalloc byte[4];
            int length = file.ReadAtLeast(prefix, prefix.Length, throwOnEndOfStream: false);
            file.Position -= length;
            encoding = prefix[..length] switch
            {
                [0xff, 0xfe, 0, 0] => new UTF32Encoding(false, true, true),
                [0, 0, 0xfe, 0xff] => new UTF32Encoding(true, true, true),
                [0xff, 0xfe, ..] => new UnicodeEncoding(false, true, true),
                [0xfe, 0xff, ..] => new UnicodeEncoding(true, true, true),
                _ => encoding
            };
        }
        return new StreamReader(stream, encoding, detectEncodingFromByteOrderMarks: false, leaveOpen: true);
    }

    internal sealed class Settings : CommandSettings
    {
        [CommandOption("-i|--input <FILE>")]
        [Description("JSON array or NDJSON (one command per line), from a file or stdin. Use '-' or omit --input for stdin.")]
        public string? InputFile { get; init; }

        [CommandOption("-s|--session <SESSION>")]
        [Description("Default session ID. Overridden by per-command sessionId. Captured from session.open/create/attach if not set.")]
        public string? SessionId { get; init; }

        [CommandOption("--stop-on-error")]
        [Description("Stop execution on first error (default: continue all commands).")]
        public bool StopOnError { get; init; }

        [CommandOption("--stream")]
        [Description("Process stdin incrementally: one JSON command per line, one flushed result per command. Waits for more commands until EOF. Cannot be combined with an input file.")]
        public bool Stream { get; init; }
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "CLI batch boundary reports input and execution failures and exits nonzero. JSON parse diagnostics retain type and numeric positions without exposing token-bearing parser messages.")]
    public override async Task<int> ExecuteAsync(CommandContext context, Settings settings, CancellationToken cancellationToken)
    {
        if (settings.SessionId is not null && string.IsNullOrWhiteSpace(settings.SessionId))
            return CliErrorOutput.WriteError("--session must be a non-empty string.");

        using var connection = new BatchConnection(CliCommandRuntime.Current, settings.SessionId);
        if (settings.Stream)
            return await ExecuteStreamingAsync(settings, connection, cancellationToken);

        // Read commands from file or stdin
        List<BatchEntry> commands;
        try
        {
            commands = await ReadCommandsAsync(settings.InputFile, cancellationToken);
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
        {
            return ReportCancellation();
        }
        catch (DecoderFallbackException)
        {
            var message = settings.InputFile is null or "" or "-"
                ? "Batch input must be UTF-8."
                : "Invalid batch file encoding. Use UTF-8 or BOM-marked UTF-16 or UTF-32.";
            return CliErrorOutput.WriteError($"{message} {BatchHelp.InputHint}", "InvalidInput");
        }
        catch (JsonException ex)
        {
            var safeMessage = "Batch input is not valid JSON command data. " +
                $"LineNumber: {ex.LineNumber}; BytePositionInLine: {ex.BytePositionInLine}. {BatchHelp.InputHint}";
            return CliErrorOutput.WriteException(new JsonException(safeMessage,
                path: null, lineNumber: ex.LineNumber, bytePositionInLine: ex.BytePositionInLine), "InvalidInput");
        }
        catch (Exception ex)
        {
            CliCommandRuntime.Current.Error.WriteLine(BatchHelp.InputHint);
            return CliErrorOutput.WriteException(ex);
        }

        if (commands.Count == 0)
        {
            WriteError($"No commands provided. {BatchHelp.InputHint}");
            return 1;
        }

        // Validate all commands have a command field
        for (int i = 0; i < commands.Count; i++)
        {
            if (string.IsNullOrWhiteSpace(commands[i].Command))
            {
                WriteError($"Command at index {i} is missing the 'command' field. {BatchHelp.InputHint}");
                return 1;
            }
        }

        return await ExecuteCommandsAsync(settings, connection, commands, 0, cancellationToken);
    }

    private static async Task<int> ExecuteStreamingAsync(Settings settings, BatchConnection connection,
        CancellationToken cancellationToken)
    {
        if (settings.InputFile is not (null or "" or "-"))
        {
            WriteError("--stream reads NDJSON from stdin. Omit --input or use --input -.");
            return 1;
        }

        var runtime = CliCommandRuntime.Current;
        // Frame redirected input before decoding. Latin1 maps each byte to one character,
        // so malformed UTF-8 later in the pipe cannot invalidate an earlier command.
        using var frames = Console.IsInputRedirected && ReferenceEquals(runtime.Input, Console.In)
            ? new StreamReader(Console.OpenStandardInput(), Encoding.Latin1, detectEncodingFromByteOrderMarks: false)
            : null;
        var utf8 = new UTF8Encoding(false, true);
        bool firstLine = true;
        int index = 0;
        bool failed = false;
        while (true)
        {
            cancellationToken.ThrowIfCancellationRequested();
            string? line;
            try
            {
                line = await ReadStreamingLineAsync(frames ?? runtime.Input, cancellationToken);
                if (frames is not null && line is not null)
                {
                    line = utf8.GetString(Encoding.Latin1.GetBytes(line));
                    if (firstLine && line.StartsWith('\uFEFF'))
                        line = line[1..];
                    firstLine = false;
                }
            }
            catch (DecoderFallbackException)
            {
                WriteValidationError(index, new BatchEntry(), new ArgumentException("Batch input must be UTF-8."), 0);
                await runtime.Output.FlushAsync(CancellationToken.None);
                return 1;
            }

            if (line is null)
                break;
            if (string.IsNullOrWhiteSpace(line))
                continue;

            BatchEntry? entry;
            try
            {
                entry = JsonSerializer.Deserialize<BatchEntry>(line, BatchJsonOptions);
            }
            catch (JsonException)
            {
                // Parser messages can contain credentials. Report only the item index.
                entry = null;
            }

            if (string.IsNullOrWhiteSpace(entry?.Command))
            {
                WriteValidationError(index, new BatchEntry(),
                    new ArgumentException("Each line must be a JSON command object with a nonempty command field."), 0);
                await runtime.Output.FlushAsync(CancellationToken.None);
                failed = true;
                if (settings.StopOnError)
                    return 1;
            }
            else if (await ExecuteCommandsAsync(settings, connection, [entry], index, cancellationToken) != 0)
            {
                failed = true;
                if (settings.StopOnError || connection.StopRequired || cancellationToken.IsCancellationRequested)
                    return 1;
            }
            index++;
        }

        if (index == 0)
        {
            WriteError($"No commands provided. {BatchHelp.InputHint}");
            return 1;
        }
        return failed ? 1 : 0;
    }

    private static Task<string?> ReadStreamingLineAsync(TextReader input, CancellationToken cancellationToken)
    {
        // Console.In performs its asynchronous reads synchronously, so its cancellation token
        // cannot interrupt an idle redirected stdin. Keep the blocking read off the command path
        // and let cancellation dispose the connected client without waiting for another line/EOF.
        return Task.Run(input.ReadLine, CancellationToken.None).WaitAsync(cancellationToken);
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "Batch records startup failures as not dispatched and in-flight communication failures as unknown outcomes.")]
    private static async Task<int> ExecuteCommandsAsync(Settings settings, BatchConnection connection,
        List<BatchEntry> commands, int offset, CancellationToken cancellationToken)
    {
        int ReportBeforeDispatch(int position) => settings.Stream
            ? ReportCancellation(offset + position + 1)
            : ReportCancellation(position + 1, commands.Count);

        // Service routing and its policy checks use canonical names. Keep the
        // supplied spelling for the item's output, like MCP batch.
        var canonicalCommands = commands.Select(entry => entry.Command.ToLowerInvariant()).ToArray();

        // Admit the whole batch with the same names used for dispatch, before
        // argument validation or any connection.
        if (!string.IsNullOrEmpty(settings.InputFile) && settings.InputFile != "-"
            && canonicalCommands.Any(_CliCategoryMetadata.RequiresBatchStdin))
        {
            WriteError(_CliCategoryMetadata.BatchStdinOnlyMessage);
            return 1;
        }

        var validationErrors = new Dictionary<int, (Exception Cause, long DurationMs)>();
        var validationDurations = new long[commands.Count];
        var receiptLookups = new Guid?[commands.Count];
        var boundArgs = new string?[commands.Count];
        var callerDirectory = Environment.CurrentDirectory;
        for (int i = 0; i < commands.Count; i++)
        {
            if (cancellationToken.IsCancellationRequested)
                return settings.Stream ? ReportBeforeDispatch(0) : ReportCancellation();

            var cmd = commands[i];
            var command = canonicalCommands[i];
            var argsJson = cmd.Args.HasValue && cmd.Args.Value.ValueKind != JsonValueKind.Undefined
                ? cmd.Args.Value.GetRawText()
                : null;
            var validationStopwatch = Stopwatch.StartNew();
            try
            {
                if (cmd.SessionId is not null && string.IsNullOrWhiteSpace(cmd.SessionId))
                    throw new ArgumentException("sessionId must be a non-empty string.");
                ServiceRegistry.ValidateCommandArguments(command, argsJson);
                if (IsDiagnosticRead(command))
                {
                    ExcelMcpService.ValidateSessionActionArguments(command["session.".Length..], argsJson);
                    if (command == OperationReceipts.LookupCommand)
                        receiptLookups[i] = ReadLookupOperationId(argsJson);
                }
                if (cmd.OperationId is { } operationId)
                    OperationReceipts.ValidateTracking(command, operationId);
                var bound = ServiceRegistry.BindLocalInputFileArguments(command, argsJson, callerDirectory);
                (bound, _) = CliInputPolicy.BindArtifactPaths(command, bound, callerDirectory);
                if (!ReferenceEquals(bound, argsJson))
                    boundArgs[i] = bound;
            }
            catch (Exception ex) when (ex is ArgumentException or JsonException or IOException or UnauthorizedAccessException)
            {
                validationStopwatch.Stop();
                validationErrors[i] = (ex, validationStopwatch.ElapsedMilliseconds);
                CliTelemetry.TrackLocalFailure(
                    command,
                    validationStopwatch.ElapsedMilliseconds,
                    "InvalidInput");
            }
            validationDurations[i] = validationStopwatch.ElapsedMilliseconds;
        }

        if (cancellationToken.IsCancellationRequested)
            return settings.Stream ? ReportBeforeDispatch(0) : ReportCancellation();

        if (validationErrors.Count == commands.Count ||
            (settings.StopOnError && validationErrors.ContainsKey(0)))
        {
            foreach (var validationError in validationErrors.OrderBy(error => error.Key))
            {
                WriteValidationError(offset + validationError.Key, commands[validationError.Key],
                    validationError.Value.Cause, validationError.Value.DurationMs);
                if (settings.Stream)
                    await CliCommandRuntime.Current.Output.FlushAsync(CancellationToken.None);
                if (settings.StopOnError)
                {
                    break;
                }
            }
            return 1;
        }

        Exception? connectionFailure = null;
        bool hasErrors = false;

        for (int i = 0; i < commands.Count; i++)
        {
            if (cancellationToken.IsCancellationRequested)
                return ReportBeforeDispatch(i);

            var cmd = commands[i];
            var command = canonicalCommands[i];
            int index = offset + i;
            string progress = settings.Stream ? $"Batch stream {index + 1}" : $"Batch {i + 1}/{commands.Count}";
            var itemTimer = Stopwatch.StartNew();
            var sessionId = command == "session.list" || ExcelController.IsPackageInspection(command)
                || ExcelController.SelectsWorkbookWithoutSession(command)
                ? null : cmd.SessionId ?? connection.ActiveSession;
            if (validationErrors.TryGetValue(i, out var validationError))
            {
                WriteValidationError(index, cmd, validationError.Cause, validationError.DurationMs);

                hasErrors = true;
                if (settings.StopOnError)
                {
                    break;
                }
                continue;
            }
            var diagnostic = IsDiagnosticRead(command);
            if (diagnostic && command != "session.list" && string.IsNullOrWhiteSpace(sessionId))
            {
                WriteValidationError(index, cmd, new ArgumentException("Session ID is required."), validationDurations[i]);
                if (settings.Stream)
                    await CliCommandRuntime.Current.Output.FlushAsync(CancellationToken.None);
                hasErrors = true;
                if (settings.StopOnError)
                    break;
                continue;
            }

            var readOnlyServiceControl = command is "service.status" or "service.ping";
            var useControlDeadline = diagnostic || readOnlyServiceControl || command == "service.shutdown";
            // Diagnostics and service controls operate on an existing daemon. Only ordinary work may start one.
            if (!useControlDeadline)
            {
                if (connectionFailure is null)
                {
                    try
                    {
                        await connection.ConnectAsync(cancellationToken);
                    }
                    catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
                    {
                        if (settings.Stream) throw;
                        return ReportBeforeDispatch(i);
                    }
                    catch (Exception ex)
                    {
                        // Keep one startup deadline per batch. Diagnostic reads can still use the control endpoint.
                        connectionFailure = ex;
                    }
                }

                if (connectionFailure is not null)
                {
                    if (cancellationToken.IsCancellationRequested)
                        return ReportBeforeDispatch(i);

                    var durationMs = itemTimer.ElapsedMilliseconds + validationDurations[i];
                    var category = OperationFailureClassifier.Classify(connectionFailure) ?? "ServiceStartup";
                    var failure = new ServiceResponse
                    {
                        Command = command,
                        SessionId = sessionId,
                        ErrorMessage = $"Daemon connection failed before command dispatch: {connectionFailure.Message}",
                        ErrorCategory = category,
                        ExceptionType = connectionFailure.GetType().Name,
                        HResult = OperationFailureClassifier.GetComHResult(connectionFailure),
                        InnerError = connectionFailure.InnerException?.Message,
                        PartialState = JsonSerializer.Serialize(new { outcome = "not-dispatched" }, ServiceProtocol.JsonOptions)
                    };
                    CliTelemetry.TrackLocalFailure(command, durationMs, category);
                    CliResultOutput.Write(failure, cmd.Command, durationMs, index);
                    await CliCommandRuntime.Current.Output.FlushAsync(CancellationToken.None);
                    CliCommandRuntime.Current.Error.WriteLine($"{progress}: {cmd.Command} failed.");
                    hasErrors = true;
                    if (settings.StopOnError)
                        break;
                    continue;
                }
            }

            // Build the service request
            var request = new ServiceRequest
            {
                Command = command,
                SessionId = sessionId,
                Args = boundArgs[i] ?? cmd.Args?.GetRawText(),
                Source = "cli-batch",
                OperationId = cmd.OperationId
            };

            ServiceResponse response;
            CliCommandRuntime.Current.Error.WriteLine($"{progress}: {cmd.Command} started.");
            try
            {
                await CliCommandRuntime.Current.Error.FlushAsync(cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
            {
                return ReportBeforeDispatch(i);
            }

            try
            {
                response = await CliTelemetry.TrackCommandAsync(
                    request,
                    () => connection.SendAsync(request, useControlDeadline, cancellationToken));
            }
            catch (Exception ex)
            {
                response = new ServiceResponse
                {
                    Success = false,
                    ErrorMessage = $"Communication error: {ex.Message}",
                    ErrorCategory = OperationFailureClassifier.Classify(ex),
                    ExceptionType = ex.GetType().Name,
                    HResult = OperationFailureClassifier.GetComHResult(ex),
                    InnerError = ex.InnerException?.Message,
                    PartialState = JsonSerializer.Serialize(new
                    {
                        outcome = "unknown",
                        message = "Command completion could not be confirmed after a communication failure. Excel work may still be running."
                    }, ServiceProtocol.JsonOptions)
                };
            }

            ResultJson outcome;
            try
            {
                outcome = connection.ReadResponse(request, response, receiptLookups[i]);
            }
            // Duplicate JSON properties can throw ArgumentException when JsonObject first reads them.
            catch (Exception ex) when (ex is JsonException or ArgumentException)
            {
                var readOnly = readOnlyServiceControl || ServiceRegistry.GetResultContract(command) is { ReadOnly: true };
                var message = readOnly
                    ? "The daemon returned an invalid response for this read operation."
                    : "The daemon returned an invalid response. Command completion could not be confirmed.";
                outcome = response.ReadMalformedResult(command, request.SessionId, ex, message, readOnly);
            }
            // Auto-capture sessionId from session.open/create/attach results
            if (outcome.Success && connection.ActiveSession == null &&
                command is "session.open" or "session.attach" or "session.create")
            {
                connection.ActiveSession = outcome.Data?["sessionId"]?.GetValue<string>();
            }

            // Auto-clear session on session.close
            if (outcome.Success &&
                command == "session.close" &&
                string.Equals(sessionId, connection.ActiveSession, StringComparison.OrdinalIgnoreCase))
            {
                connection.ActiveSession = null;
            }

            // Output result as NDJSON line. A delivered result reporting success:false
            // is a failed item, matching single-command exit codes and MCP isError.
            var itemSucceeded = outcome.Success;
            CliResultOutput.Write(outcome, cmd.Command, itemTimer.ElapsedMilliseconds + validationDurations[i], index);
            await CliCommandRuntime.Current.Output.FlushAsync(CancellationToken.None);
            CliCommandRuntime.Current.Error.WriteLine(
                $"{progress}: {cmd.Command} {(itemSucceeded ? "completed" : "failed")}.");

            if (!itemSucceeded)
            {
                hasErrors = true;
                connection.StopRequired = outcome.CompletionUnconfirmed && !readOnlyServiceControl;
                if (settings.StopOnError || cancellationToken.IsCancellationRequested || connection.StopRequired)
                    break;
            }
        }

        return hasErrors ? 1 : 0;
    }

    private static bool IsDiagnosticRead(string command) =>
        command is "session.list" or OperationReceipts.LookupCommand or ExcelController.ProcessDiagnosticsCommand;

    private static Guid ReadLookupOperationId(string? args)
    {
        using var document = JsonDocument.Parse(args ?? "{}");
        var root = document.RootElement;
        if (root.ValueKind == JsonValueKind.Object && root.TryGetProperty("originalControllerId", out var original))
            OperationReceipts.ParseControllerId(original.ValueKind == JsonValueKind.String ? original.GetString() : null);
        return OperationReceipts.ParseId(root.ValueKind == JsonValueKind.Object
            && root.TryGetProperty("operationId", out var value) && value.ValueKind == JsonValueKind.String
            ? value.GetString() : null);
    }

    private sealed class BatchConnection(CliCommandRuntime runtime, string? initialSession) : IDisposable
    {
        internal string? ActiveSession { get; set; } = initialSession;
        internal bool StopRequired { get; set; }

        private readonly string _pipeName = DaemonAutoStart.GetPipeName();
        private ICliRequestClient? _client;

        internal async Task ConnectAsync(CancellationToken cancellationToken) =>
            _client ??= await runtime.ClientFactory.ConnectAsync(cancellationToken);

        internal Task<ServiceResponse> SendAsync(
            ServiceRequest request, bool useControlDeadline, CancellationToken cancellationToken) =>
            // A cached workbook client still uses the workbook request timeout on its control pipe.
            useControlDeadline
                ? runtime.DaemonConnection.SendControlRequestAsync(
                    _pipeName, request, cancellationToken, DaemonConnectionPolicy.ControlTimeout)
                : (_client ?? throw new InvalidOperationException("The batch client is not connected."))
                    .SendAsync(request, cancellationToken);

        internal ResultJson ReadResponse(ServiceRequest request, ServiceResponse response, Guid? lookupId) =>
            request.Command switch
            {
                "session.list" => SessionListCommand.ReadResponse(
                    response, runtime.DaemonConnection, _pipeName, ServiceProtocol.BatchResponseDocumentOptions),
                OperationReceipts.LookupCommand when lookupId.HasValue =>
                    SessionOperationResultCommand.ReadResponse(
                        response, runtime.DaemonConnection, _pipeName, lookupId.Value, ServiceProtocol.BatchResponseDocumentOptions),
                _ => response.ReadCommandResult(request, ServiceProtocol.BatchResponseDocumentOptions)
            };

        public void Dispose() => _client?.Dispose();
    }

    private static string ExplainValidationError(string command, string error)
    {
        var parts = command.Split('.', 2);
        if (parts.Length == 2 &&
            _CliCategoryMetadata.ActionParametersByCommand.TryGetValue(parts[0], out var actions) &&
            actions.ContainsKey(parts[1]))
        {
            return $"{error} See 'excelcli {parts[0]} {parts[1]} --help' for batch argument names.";
        }

        var words = command.Split([' ', '\t', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries);
        if (words.Length == 2 &&
            _CliCategoryMetadata.ActionParametersByCommand.TryGetValue(words[0], out var validActions))
        {
            var action = validActions.Keys.FirstOrDefault(candidate =>
                string.Equals(candidate, words[1], StringComparison.OrdinalIgnoreCase));
            if (action != null)
            {
                var group = _CliCategoryMetadata.Categories.Single(category =>
                    string.Equals(category.CliCommandName, words[0], StringComparison.OrdinalIgnoreCase));
                return $"{error} Use '{group.CliCommandName}.{action}' for the command field. {BatchHelp.InputHint}";
            }
        }

        return $"{error} Batch commands use 'group.action', for example 'diag.ping'. {BatchHelp.InputHint}";
    }

    private static void WriteValidationError(int index, BatchEntry entry, Exception error, long durationMs)
    {
        CliResultOutput.Write(new ServiceResponse
        {
            Command = entry.Command,
            Success = false,
            ErrorCategory = "InvalidInput",
            ErrorMessage = ExplainValidationError(entry.Command, error.Message),
            ExceptionType = error.GetType().Name,
            HResult = OperationFailureClassifier.GetComHResult(error),
            InnerError = error.InnerException?.Message
        }, entry.Command, durationMs: durationMs, index: index);
    }

    /// <summary>
    /// Reads commands from a JSON file (array format) or stdin (NDJSON format).
    /// Auto-detects format: if content starts with '[', parses as JSON array; otherwise NDJSON.
    /// </summary>
    private static async Task<List<BatchEntry>> ReadCommandsAsync(string? inputFile, CancellationToken cancellationToken)
    {
        string content;

        if (string.IsNullOrEmpty(inputFile) || inputFile == "-")
        {
            var input = CliCommandRuntime.Current.Input;
            // Console.In performs synchronous reads even through its async API.
            // A canceled invocation can leave that read to end with the CLI process.
            content = cancellationToken.CanBeCanceled && ReferenceEquals(input, Console.In)
                ? await Task.Run(input.ReadToEnd, cancellationToken).WaitAsync(cancellationToken)
                : await input.ReadToEndAsync(cancellationToken);
        }
        else
        {
            // Read from file
            var fullPath = Path.GetFullPath(inputFile);
            if (!File.Exists(fullPath))
            {
                throw new FileNotFoundException($"Input file not found: {fullPath}");
            }
            using var file = File.OpenRead(fullPath);
            using var reader = OpenInput(file);
            content = await reader.ReadToEndAsync(cancellationToken);
        }

        cancellationToken.ThrowIfCancellationRequested();
        var trimmed = content.AsSpan().Trim();

        if (trimmed.IsEmpty)
        {
            return [];
        }

        // Auto-detect format: JSON array vs NDJSON
        if (trimmed[0] == '[')
        {
            // JSON array format
            var entries = ParseInput<List<BatchEntry>>(content, 0)
                ?? throw new ArgumentException("Batch input must contain command objects.");
            if (entries.Any(entry => entry is null))
                throw new ArgumentException("Every batch item must be a command object, not null.");
            return entries;
        }

        // NDJSON format: one JSON object per non-empty line
        var commands = new List<BatchEntry>();
        var lineNumber = 0;
        foreach (var range in content.AsSpan().Split('\n'))
        {
            var line = content.AsSpan(range);
            if (!line.IsWhiteSpace())
            {
                var entry = ParseInput<BatchEntry>(line, lineNumber);
                commands.Add(entry ?? throw new ArgumentException("Every batch line must be a command object, not null."));
            }
            lineNumber++;
        }

        return commands;
    }

    private static T? ParseInput<T>(ReadOnlySpan<char> source, int firstLine)
    {
        var trimmed = source.TrimStart();
        try
        {
            return JsonSerializer.Deserialize<T>(trimmed.TrimEnd(), BatchJsonOptions);
        }
        catch (JsonException ex)
        {
            // The serializer reports UTF-8 byte positions relative to the trimmed input.
            var prefix = source[..(source.Length - trimmed.Length)];
            var offset = ex.LineNumber == 0 ? Encoding.UTF8.GetByteCount(prefix[(prefix.LastIndexOf('\n') + 1)..]) : 0;
            throw new JsonException("Invalid batch JSON.", null,
                firstLine + prefix.Count('\n') + ex.LineNumber, offset + ex.BytePositionInLine, ex);
        }
    }

    private static void WriteError(string message)
    {
        CliErrorOutput.WriteError(message, "InvalidInput");
    }

    private static int ReportCancellation(int nextCommand = 0, int commandCount = 0)
    {
        CliCommandRuntime.Current.Error.WriteLine(nextCommand == 0
            ? "Batch canceled before any commands were sent."
            : commandCount == 0 ? $"Batch stream canceled before command {nextCommand} was sent."
            : $"Batch canceled before command {nextCommand}/{commandCount} was sent.");
        return 1;
    }

    // JSON options for batch I/O — camelCase, skip nulls for clean output
    private static readonly JsonSerializerOptions BatchJsonOptions = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = false,
        AllowDuplicateProperties = false,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow
    };

    // ── Models ──────────────────────────────────────────────────────

    private sealed class BatchEntry
    {
        [JsonPropertyName("command")]
        public string Command { get; init; } = string.Empty;

        [JsonPropertyName("sessionId")]
        public string? SessionId { get; init; }

        [JsonPropertyName("operationId")]
        public string? OperationId { get; init; }

        [JsonPropertyName("args")]
        public JsonElement? Args { get; init; }
    }

}
