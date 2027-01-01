using System.ComponentModel;
using System.Text.Json;
using Sbroenne.ExcelMcp.CLI.Infrastructure;
using Sbroenne.ExcelMcp.Core.Models.Actions;
using Sbroenne.ExcelMcp.Service;
using Sbroenne.ExcelMcp.Generated;
using Spectre.Console.Cli;

namespace Sbroenne.ExcelMcp.CLI.Commands;

/// <summary>
/// Lists available actions for CLI commands.
/// </summary>
internal sealed class ListActionsCommand : Command<ListActionsCommand.Settings>
{
    public override int Execute(CommandContext context, Settings settings, CancellationToken cancellationToken)
    {
        // Session commands use the shared file action contract instead of generated metadata.
        var actionsByCommand = new Dictionary<string, IEnumerable<string>>(
            _CliCategoryMetadata.ValidActionsByCommand.Select(kv =>
                new KeyValuePair<string, IEnumerable<string>>(kv.Key, kv.Value)),
            StringComparer.OrdinalIgnoreCase)
        {
            ["session"] = Enum.GetValues<FileAction>().Select(action => action.ToActionString())
        };

        if (!string.IsNullOrWhiteSpace(settings.CommandName))
        {
            var key = settings.CommandName.Trim().ToLowerInvariant();
            if (!actionsByCommand.TryGetValue(key, out var actions))
            {
                var error = new { success = false, errorMessage = $"Unknown command '{key}'." };
                return CliResultOutput.WriteJson(JsonSerializer.Serialize(error, ServiceProtocol.JsonOptions), "list-actions");
            }

            var result = new
            {
                success = true,
                command = key,
                actions = actions.OrderBy(a => a, StringComparer.OrdinalIgnoreCase).ToArray()
            };
            return CliResultOutput.WriteJson(JsonSerializer.Serialize(result, ServiceProtocol.JsonOptions), "list-actions");
        }

        var all = actionsByCommand.ToDictionary(
            pair => pair.Key,
            pair => pair.Value.OrderBy(a => a, StringComparer.OrdinalIgnoreCase).ToArray(),
            StringComparer.OrdinalIgnoreCase);

        var payload = new
        {
            success = true,
            workflow = "Open or create with an absolute path, or use session discover then session attach --workbook-id <id>. Use the returned sessionId with --session <id>. The example assumes a downloaded sample. Closing discards unsaved edits unless you add --save. Service shutdown leaves newly attached workbooks open.",
            example = @"session open C:\Work\ExcelMcp-Sample-Sales.xlsx --read-only -> returns data.sessionId -> sheet list --session <id> -> session close --session <id>",
            commands = all
        };
        return CliResultOutput.WriteJson(JsonSerializer.Serialize(payload, ServiceProtocol.JsonOptions), "list-actions");
    }

    internal sealed class Settings : CommandSettings
    {
        [CommandArgument(0, "[COMMAND]")]
        [Description("Command name to list actions for (omit to list all commands)")]
        public string? CommandName { get; init; }
    }
}
