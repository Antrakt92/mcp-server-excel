namespace Sbroenne.ExcelMcp.Core.Models;

/// <summary>Observations of the native Compile command. No project is saved or run.</summary>
public sealed class VbaCompileResult : OperationResult
{
    /// <summary>commandReturned, disabled, or unconfirmed. Disabled alone does not establish a successful compile.</summary>
    public string Status { get; set; } = string.Empty;

    /// <summary>Whether Excel's native Compile command was requested.</summary>
    public bool CommandAttempted { get; set; }

    /// <summary>Stops dependent batch operations if Excel did not confirm the command transition.</summary>
    public VbaCompilePartialState? PartialState => CommandAttempted && !Success ? new("unknown") : null;
}

/// <summary>Unconfirmed execution for CLI and MCP batch readers.</summary>
public sealed record VbaCompilePartialState(string Outcome);
