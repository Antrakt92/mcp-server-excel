using System.Reflection;
using System.Text.Json.Serialization;

namespace Sbroenne.ExcelMcp.Service;

/// <summary>Build loaded by the answering controller, independent of the client and worker generations.</summary>
internal sealed record ControllerBuild(
    string Host,
    string Version,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.Never)] string? SourceCommit)
{
    internal static ControllerBuild Current { get; } = Read();

    private static ControllerBuild Read()
    {
        var entry = Assembly.GetEntryAssembly();
        var (host, assembly) = entry?.GetName().Name switch
        {
            "excelcli" => ("cli", entry!),
            "Sbroenne.ExcelMcp.McpServer" => ("mcp", entry!),
            _ => ("service", typeof(ExcelController).Assembly)
        };
        var informational = assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion;
        return new(host, ReleaseVersionChecker.ReadCurrentVersion(assembly), ReadCommit(informational));
    }

    // Fork builds append exactly +<commit>. Never forward arbitrary build metadata.
    internal static string? ReadCommit(string? informational)
    {
        if (informational is null)
            return null;
        var separator = informational.IndexOf('+');
        if (separator <= 0 || informational.Length - separator != 41)
            return null;
        var suffix = informational[(separator + 1)..];
        return suffix.All(char.IsAsciiHexDigit) ? suffix : null;
    }
}
