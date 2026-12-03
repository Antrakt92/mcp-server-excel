namespace Sbroenne.ExcelMcp.Core.Attributes;

/// <summary>
/// Exposes the named service actions through a separate read-only MCP tool.
/// The generated tool name is the interface MCP tool name with "_read" appended.
/// </summary>
[AttributeUsage(AttributeTargets.Interface, AllowMultiple = false, Inherited = false)]
public sealed class McpReadOnlyActionsAttribute : Attribute
{
    /// <summary>Records the action names for the tool generator.</summary>
    public McpReadOnlyActionsAttribute(params string[] actionNames)
    {
        // The generator reads the constructor arguments from attribute metadata.
        _ = actionNames;
    }
}
