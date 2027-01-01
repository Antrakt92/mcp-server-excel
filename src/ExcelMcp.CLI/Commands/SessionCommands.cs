using System.ComponentModel;
using System.Text.Json;
using System.Text.Json.Nodes;
using Sbroenne.ExcelMcp.CLI.Infrastructure;
using Sbroenne.ExcelMcp.CLI.Telemetry;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;
using Sbroenne.ExcelMcp.Service;
using Spectre.Console.Cli;

namespace Sbroenne.ExcelMcp.CLI.Commands;

// ============================================================================
// SESSION COMMANDS
// ============================================================================

internal sealed class SessionDiscoverCommand : AsyncCommand
{
    public override async Task<int> ExecuteAsync(CommandContext context, CancellationToken cancellationToken)
    {
        using var client = await CliCommandRuntime.Current.ClientFactory.ConnectAsync(cancellationToken);
        var request = new ServiceRequest { Command = "session.discover" };
        var response = await CliTelemetry.TrackCommandAsync(
            request, () => client.SendAsync(request, cancellationToken));
        return CliResultOutput.Write(response, request.Command);
    }
}

internal sealed class SessionAttachCommand : AsyncCommand<SessionAttachCommand.Settings>
{
    public override async Task<int> ExecuteAsync(
        CommandContext context, Settings settings, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(settings.WorkbookId))
            return CliErrorOutput.WriteError("Open-workbook identifier is required.");

        using var client = await CliCommandRuntime.Current.ClientFactory.ConnectAsync(cancellationToken);
        var request = new ServiceRequest
        {
            Command = "session.attach",
            Args = JsonSerializer.Serialize(
                new { workbookId = settings.WorkbookId }, ServiceProtocol.JsonOptions)
        };
        var response = await CliTelemetry.TrackCommandAsync(
            request, () => client.SendAsync(request, cancellationToken));
        return CliResultOutput.Write(response, request.Command);
    }

    internal sealed class Settings : CommandSettings
    {
        [CommandOption("--workbook-id <ID>")]
        [Description("Open-workbook identifier returned by session discover")]
        public string WorkbookId { get; init; } = string.Empty;
    }
}

internal sealed class SessionCreateCommand : AsyncCommand<SessionCreateCommand.Settings>
{
    public override async Task<int> ExecuteAsync(CommandContext context, Settings settings, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(settings.FilePath))
        {
            return CliErrorOutput.WriteError("File path is required.");
        }

        try
        {
            ParameterTransforms.ValidateTimeoutSeconds(
                settings.TimeoutSeconds,
                "timeoutSeconds",
                minimumSeconds: 10,
                maximumSeconds: 3600);
        }
        catch (ArgumentOutOfRangeException ex)
        {
            return CliErrorOutput.WriteError(ex.Message);
        }

        using var client = await CliCommandRuntime.Current.ClientFactory.ConnectAsync(cancellationToken);
        var request = new ServiceRequest
        {
            Command = "session.create",
            Args = JsonSerializer.Serialize(new
            {
                filePath = settings.FilePath,
                show = settings.Show,
                timeoutSeconds = settings.TimeoutSeconds
            }, ServiceProtocol.JsonOptions)
        };
        var response = await CliTelemetry.TrackCommandAsync(
            request,
            () => client.SendAsync(request, cancellationToken));

        return CliResultOutput.Write(response, request.Command);
    }

    internal sealed class Settings : CommandSettings
    {
        [CommandArgument(0, "<FILE>")]
        [Description("Path to the new Excel file to create")]
        public string FilePath { get; init; } = string.Empty;

        [CommandOption("--timeout-seconds <SECONDS>")]
        [Description("Session open/create and operation timeout in whole seconds (default: 120; range: 10-3600)")]
        public int? TimeoutSeconds { get; init; }

        [CommandOption("--show")]
        [Description("Show the Excel window for IRM/auth prompts instead of running hidden")]
        public bool Show { get; init; }

    }
}

internal sealed class SessionOpenCommand : AsyncCommand<SessionOpenCommand.Settings>
{
    public override async Task<int> ExecuteAsync(CommandContext context, Settings settings, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(settings.FilePath))
        {
            return CliErrorOutput.WriteError("File path is required.");
        }

        try
        {
            ParameterTransforms.ValidateTimeoutSeconds(
                settings.TimeoutSeconds,
                "timeoutSeconds",
                minimumSeconds: 10,
                maximumSeconds: 3600);
        }
        catch (ArgumentOutOfRangeException ex)
        {
            return CliErrorOutput.WriteError(ex.Message);
        }

        using var client = await CliCommandRuntime.Current.ClientFactory.ConnectAsync(cancellationToken);
        var request = new ServiceRequest
        {
            Command = "session.open",
            Args = JsonSerializer.Serialize(new
            {
                filePath = settings.FilePath,
                show = settings.Show,
                readOnly = settings.ReadOnly ? (bool?)true : null,
                timeoutSeconds = settings.TimeoutSeconds
            }, ServiceProtocol.JsonOptions)
        };
        var response = await CliTelemetry.TrackCommandAsync(
            request,
            () => client.SendAsync(request, cancellationToken));

        return CliResultOutput.Write(response, request.Command);
    }

    internal sealed class Settings : CommandSettings
    {
        [CommandArgument(0, "<FILE>")]
        [Description("Absolute Windows path or URL. Excel determines what it can open; use --show to answer prompts")]
        public string FilePath { get; init; } = string.Empty;

        [CommandOption("--timeout-seconds <SECONDS>")]
        [Description("Session open and operation timeout in whole seconds (default: 120; range: 10-3600)")]
        public int? TimeoutSeconds { get; init; }

        [CommandOption("--show")]
        [Description("Show the Excel window for IRM/auth prompts instead of running hidden")]
        public bool Show { get; init; }

        [CommandOption("--read-only")]
        [Description("Persistent audit session: reject mutations, calculation, macro execution, security changes and saving")]
        public bool ReadOnly { get; init; }

    }
}

internal sealed class SessionSaveCommand : AsyncCommand<SessionSaveCommand.Settings>
{
    public override async Task<int> ExecuteAsync(CommandContext context, Settings settings, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(settings.SessionId))
            return CliErrorOutput.WriteError("Session ID is required.");

        using var client = await CliCommandRuntime.Current.ClientFactory.ConnectAsync(cancellationToken);
        var request = new ServiceRequest { Command = "session.save", SessionId = settings.SessionId };
        var response = await CliTelemetry.TrackCommandAsync(
            request, () => client.SendAsync(request, cancellationToken));
        return CliResultOutput.Write(response.ReadCommandResult(request), request.Command);
    }

    internal sealed class Settings : CommandSettings
    {
        [CommandOption("-s|--session <SESSION>")]
        [Description("Session ID to save without closing")]
        public string SessionId { get; init; } = string.Empty;
    }
}

internal sealed class SessionCloseCommand : AsyncCommand<SessionCloseCommand.Settings>
{
    public override async Task<int> ExecuteAsync(CommandContext context, Settings settings, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(settings.SessionId))
        {
            return CliErrorOutput.WriteError("Session ID is required.");
        }

        using var client = await CliCommandRuntime.Current.ClientFactory.ConnectAsync(cancellationToken);
        var request = new ServiceRequest
        {
            Command = "session.close",
            SessionId = settings.SessionId,
            Args = JsonSerializer.Serialize(new { save = settings.Save }, ServiceProtocol.JsonOptions)
        };
        var response = await CliTelemetry.TrackCommandAsync(
            request,
            () => client.SendAsync(request, cancellationToken));

        return CliResultOutput.Write(response.ReadCommandResult(request), request.Command);
    }

    internal sealed class Settings : CommandSettings
    {
        [CommandOption("-s|--session <SESSION>")]
        [Description("Session ID to close")]
        public string SessionId { get; init; } = string.Empty;

        [CommandOption("--save")]
        [Description("Save changes before closing")]
        public bool Save { get; init; }
    }
}

internal sealed class SessionListCommand : AsyncCommand<SessionListCommand.Settings>
{
    internal sealed class Settings : CommandSettings
    {
        [CommandOption("--wait-ready-seconds <SECONDS>")]
        [Description("Wait up to 0–5 seconds for unknown idle readiness to resolve (default 0). Check canClose in the returned snapshot.")]
        public int WaitReadySeconds { get; init; }
    }

    public override async Task<int> ExecuteAsync(CommandContext context, Settings settings, CancellationToken cancellationToken)
    {
        if (settings.WaitReadySeconds is < 0 or > 5)
            return CliErrorOutput.WriteError("--wait-ready-seconds must be a whole number from 0 through 5.");
        var pipeName = DaemonAutoStart.GetPipeName();
        var daemonConnection = CliCommandRuntime.Current.DaemonConnection;
        var request = new ServiceRequest
        {
            Command = "session.list",
            Args = settings.WaitReadySeconds == 0 ? null
                : JsonSerializer.Serialize(new { waitReadySeconds = settings.WaitReadySeconds }, ServiceProtocol.JsonOptions)
        };
        var response = await CliTelemetry.TrackCommandAsync(
            request,
            () => daemonConnection.SendControlRequestAsync(
                pipeName,
                request,
                cancellationToken,
                DaemonConnectionPolicy.ControlTimeout));
        return CliResultOutput.Write(ReadResponse(response, daemonConnection, pipeName), request.Command);
    }

    internal static ResultJson ReadResponse(
        ServiceResponse response,
        ICliDaemonConnection connection,
        string pipeName,
        JsonDocumentOptions documentOptions = default)
    {
        const string command = "session.list";
        if (response.Success && !string.IsNullOrWhiteSpace(response.Result))
        {
            try
            {
                var result = JsonNode.Parse(response.Result, documentOptions: documentOptions) as JsonObject
                    ?? throw new JsonException("Service returned an invalid session list response.");
                result["daemonState"] = DaemonConnectionPolicy.RunningState;
                return ResultJson.Read(result.ToJsonString(ServiceProtocol.JsonOptions), command);
            }
            catch (JsonException)
            {
                CliTelemetry.RecordFinalFailure("InvalidResponse");
                throw;
            }
        }

        if (response.Success)
        {
            response = new ServiceResponse
            {
                ErrorCategory = "InvalidResponse",
                ErrorMessage = "Service returned an invalid session list response."
            };
            CliTelemetry.RecordFinalFailure(response.ErrorCategory);
        }

        var failureState = connection.ResolveFailureState(pipeName, response);
        // A later stop cannot turn a partial inventory or lost reply into an empty success.
        if (failureState.Name == DaemonConnectionPolicy.StoppedState && response.PartialState is null)
        {
            return ResultJson.Read(JsonSerializer.Serialize(new
            {
                success = true,
                daemonState = DaemonConnectionPolicy.StoppedState,
                sessions = Array.Empty<object>(),
                count = 0
            }, ServiceProtocol.JsonOptions), command);
        }

        return ResultJson.Read(JsonSerializer.Serialize(new
        {
            daemonState = failureState.Name,
            running = failureState.Running
        }, ServiceProtocol.JsonOptions), command, documentOptions, delivered: false,
            message: response.ErrorMessage, category: response.ErrorCategory,
            sessionId: response.SessionId, exceptionType: response.ExceptionType, hresult: response.HResult,
            innerError: response.InnerError, partialState: response.PartialState);
    }
}

internal sealed class SessionOperationResultCommand : AsyncCommand<SessionOperationResultCommand.Settings>
{
    public override async Task<int> ExecuteAsync(CommandContext context, Settings settings, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(settings.SessionId))
            return CliErrorOutput.WriteError("Session ID is required.");
        Guid id;
        try
        {
            id = OperationReceipts.ParseId(settings.OperationId);
            if (settings.OriginalControllerId is { } original)
                OperationReceipts.ParseControllerId(original);
        }
        catch (ArgumentException ex)
        {
            return CliErrorOutput.WriteError(ex.Message);
        }

        var pipeName = DaemonAutoStart.GetPipeName();
        var connection = CliCommandRuntime.Current.DaemonConnection;
        var request = new ServiceRequest
        {
            Command = OperationReceipts.LookupCommand,
            SessionId = settings.SessionId,
            Args = settings.OriginalControllerId is null
                ? JsonSerializer.Serialize(new { operationId = id }, ServiceProtocol.JsonOptions)
                : JsonSerializer.Serialize(new { operationId = id, originalControllerId = settings.OriginalControllerId }, ServiceProtocol.JsonOptions)
        };
        var response = await CliTelemetry.TrackCommandAsync(request, () => connection.SendControlRequestAsync(
            pipeName, request, cancellationToken, DaemonConnectionPolicy.ControlTimeout));
        return CliResultOutput.Write(ReadResponse(response, connection, pipeName, id), request.Command);
    }

    internal static ResultJson ReadResponse(
        ServiceResponse response,
        ICliDaemonConnection connection,
        string pipeName,
        Guid operationId,
        JsonDocumentOptions documentOptions = default)
    {
        if (!response.Success && response.PartialState is null &&
            connection.ResolveFailureState(pipeName, response).Name == DaemonConnectionPolicy.StoppedState)
        {
            return ResultJson.Read(JsonSerializer.Serialize(new
            {
                success = true,
                operationId,
                state = "unknown",
                message = "The original host is stopped. Inspect the workbook before repeating the command."
            }, ServiceProtocol.JsonOptions), OperationReceipts.LookupCommand);
        }

        return response.ReadCommandResult(OperationReceipts.LookupCommand, documentOptions);
    }

    internal sealed class Settings : CommandSettings
    {
        [CommandOption("-s|--session <SESSION>")]
        [Description("Workbook session of the tracked batch command.")]
        public string? SessionId { get; init; }

        [CommandOption("--original-controller-id <UUID>")]
        [Description("Original controller UUID from session list. A different running controller can return opt-in historical evidence only. Never authorizes replay.")]
        public string? OriginalControllerId { get; init; }

        [CommandOption("--operation-id <UUID>")]
        [Description("Caller-generated UUID supplied as operationId in the original batch entry.")]
        public string? OperationId { get; init; }
    }
}

internal sealed class SessionProcessDiagnosticsCommand : AsyncCommand<SessionProcessDiagnosticsCommand.Settings>
{
    public override async Task<int> ExecuteAsync(CommandContext context, Settings settings, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(settings.SessionId))
            return CliErrorOutput.WriteError("Session ID is required.");
        var pipeName = DaemonAutoStart.GetPipeName();
        var connection = CliCommandRuntime.Current.DaemonConnection;
        var request = new ServiceRequest
        {
            Command = ExcelController.ProcessDiagnosticsCommand,
            SessionId = settings.SessionId,
            Args = JsonSerializer.Serialize(new
            {
                includeCrashEvent = settings.IncludeCrashEvent,
                includeWindows = settings.IncludeWindows ? true : (bool?)null
            }, ServiceProtocol.JsonOptions)
        };
        var response = await CliTelemetry.TrackCommandAsync(request, () => connection.SendControlRequestAsync(
            pipeName, request, cancellationToken, DaemonConnectionPolicy.ControlTimeout));
        return CliResultOutput.Write(response, request.Command);
    }

    internal sealed class Settings : CommandSettings
    {
        [CommandOption("-s|--session <SESSION>")]
        [Description("Exact current or recently closed workbook session.")]
        public string? SessionId { get; init; }

        [CommandOption("--include-crash-event")]
        [Description("Look up a matching local Application Error event after a confirmed abnormal Excel process exit.")]
        public bool IncludeCrashEvent { get; init; }

        [CommandOption("--include-windows")]
        [Description("Sample top-level windows of the live owned Excel process on the current desktop, including bounds, DPI, enabled state and same-process owner.")]
        public bool IncludeWindows { get; init; }
    }
}

internal sealed class SessionAuditPrintCommand : AsyncCommand<SessionAuditPrintCommand.Settings>
{
    public override async Task<int> ExecuteAsync(CommandContext context, Settings settings, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(settings.FilePath))
            return CliErrorOutput.WriteError("File path is required.");

        var request = new ServiceRequest
        {
            Command = ExcelController.PrintAuditCommand,
            Args = JsonSerializer.Serialize(new
            {
                filePath = settings.FilePath,
                sheetName = settings.SheetName,
                rangeAddress = settings.RangeAddress,
                summaryOnly = settings.SummaryOnly
            }, ServiceProtocol.JsonOptions)
        };
        using var client = await CliCommandRuntime.Current.ClientFactory.ConnectAsync(cancellationToken);
        var response = await CliTelemetry.TrackCommandAsync(request, () => client.SendAsync(request, cancellationToken));
        return CliResultOutput.Write(response, request.Command);
    }

    internal sealed class Settings : CommandSettings
    {
        [CommandOption("--file-path <FILE>")]
        [Description("Required absolute path to the saved XLSX/XLSM.")]
        public string? FilePath { get; init; }

        [CommandOption("--sheet-name <SHEET>")]
        [Description("Worksheet to audit. Omit to inspect visible worksheets.")]
        public string? SheetName { get; init; }

        [CommandOption("--range-address <RANGE>")]
        [Description("A1 range instead of the saved print area. Requires --sheet-name.")]
        public string? RangeAddress { get; init; }

        [CommandOption("--summary-only")]
        [Description("Return sheet counts and diagnostics without individual cell details.")]
        public bool SummaryOnly { get; init; }
    }
}

internal sealed class SessionComparePackagesCommand : AsyncCommand<SessionComparePackagesCommand.Settings>
{
    public override async Task<int> ExecuteAsync(CommandContext context, Settings settings, CancellationToken cancellationToken)
    {
        var request = new ServiceRequest
        {
            Command = ExcelController.PackageComparisonCommand,
            Args = JsonSerializer.Serialize(new
            {
                beforePath = settings.BeforePath,
                afterPath = settings.AfterPath,
                allowedParts = settings.AllowedParts,
                includeStructure = settings.IncludeStructure,
                includeVbaProject = settings.IncludeVbaProject,
                includeCellChanges = settings.IncludeCellChanges,
                changeOffset = settings.ChangeOffset,
                changeLimit = settings.ChangeLimit
            }, ServiceProtocol.JsonOptions)
        };
        using var client = await CliCommandRuntime.Current.ClientFactory.ConnectAsync(cancellationToken);
        var response = await CliTelemetry.TrackCommandAsync(request, () => client.SendAsync(request, cancellationToken));
        return CliResultOutput.Write(response, request.Command);
    }

    internal sealed class Settings : CommandSettings
    {
        [CommandOption("--before-path <FILE>")]
        [Description("Absolute path to the original saved XLSX/XLSM.")]
        public string? BeforePath { get; init; }

        [CommandOption("--after-path <FILE>")]
        [Description("Absolute path to the resulting saved XLSX/XLSM.")]
        public string? AfterPath { get; init; }

        [CommandOption("--allow-part <PART>")]
        [Description("Exact package part allowed to change. Repeat for multiple parts.")]
        public string[] AllowedParts { get; init; } = [];

        [CommandOption("--include-structure")]
        [Description("Include saved sheet identities, relationship owners, local name scopes, parent-style candidates and ActiveX/media payload counts. Does not change allowlist decisions.")]
        public bool IncludeStructure { get; init; }

        [CommandOption("--include-vba-project")]
        [Description("Compare saved VBA project data without returning contents or changing allowlist decisions. sourceDifferences explains recognized case, GUID and control order edits.")]
        public bool IncludeVbaProject { get; init; }

        [CommandOption("--include-cell-changes")]
        [Description("Count saved cell and row visibility changes with sample addresses, excluding values and formula text. If cellChanges.complete is false, ignore change counts and check reasonCode, side, part, comparedSheets and matchedSheets.")]
        public bool IncludeCellChanges { get; init; }

        [CommandOption("--change-offset <OFFSET>")]
        [Description("Zero-based part offset. Use nextChangeOffset with the same unchanged input files.")]
        public int ChangeOffset { get; init; }

        [CommandOption("--change-limit <COUNT>")]
        [Description("Part changes per page (1 to 1024, default 1024). Totals and allowlist cover every page.")]
        public int ChangeLimit { get; init; } = 1024;
    }
}

internal sealed class SessionTestCommand : AsyncCommand<SessionTestCommand.Settings>
{
    public override async Task<int> ExecuteAsync(CommandContext context, Settings settings, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(settings.FilePath))
        {
            return CliErrorOutput.WriteError("File path is required.");
        }

        try
        {
            ParameterTransforms.ValidateTimeoutSeconds(
                settings.TimeoutSeconds,
                "timeoutSeconds",
                minimumSeconds: 10,
                maximumSeconds: 3600);
        }
        catch (ArgumentOutOfRangeException ex)
        {
            return CliErrorOutput.WriteException(ex, "InvalidInput");
        }

        using var client = await CliCommandRuntime.Current.ClientFactory.ConnectAsync(cancellationToken);
        var request = new ServiceRequest
        {
            Command = "session.test",
            Args = JsonSerializer.Serialize(
                new
                {
                    filePath = settings.FilePath,
                    timeoutSeconds = settings.TimeoutSeconds
                },
                ServiceProtocol.JsonOptions)
        };
        var response = await CliTelemetry.TrackCommandAsync(
            request,
            () => client.SendAsync(request, cancellationToken));

        if (!response.Success)
        {
            return CliErrorOutput.WriteServiceError(response);
        }

        ResultJson result;
        try
        {
            result = response.ReadCommandResult(request.Command);
        }
        catch (JsonException)
        {
            CliTelemetry.RecordFinalFailure("InvalidResponse");
            throw;
        }
        if (result.Data is JsonObject data && data["canOpen"] is JsonValue canOpen &&
            canOpen.TryGetValue<bool>(out var openable) && !openable)
        {
            CliTelemetry.RecordExpectedNegative();
        }
        return CliResultOutput.Write(result, request.Command);
    }

    internal sealed class Settings : CommandSettings
    {
        [CommandArgument(0, "<FILE>")]
        [Description("Absolute Windows path or URL; remote URLs report that local file details are unavailable")]
        public string FilePath { get; init; } = string.Empty;

        [CommandOption("--timeout-seconds <SECONDS>")]
        [Description("Excel validation open timeout in whole seconds (default: 120; range: 10-3600)")]
        public int? TimeoutSeconds { get; init; }
    }
}
