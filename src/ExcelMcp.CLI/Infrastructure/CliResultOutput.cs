using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Generated;
using Sbroenne.ExcelMcp.Service;

namespace Sbroenne.ExcelMcp.CLI.Infrastructure;

internal static class CliResultOutput
{
    // Local projections such as a confirmed stopped daemon are not wire replies.
    internal static int WriteJson(string json, string? command = null)
    {
        command ??= CliCommandRuntime.Current.CommandName;
        return Write(ResultJson.Read(json, command, contract: ServiceRegistry.GetResultContract(command)), command);
    }

    internal static int Write(
        ServiceResponse response, string? command = null, long? durationMs = null,
        int? index = null)
    {
        command ??= response.Command ?? CliCommandRuntime.Current.CommandName;
        var result = response.ReadCommandResult(command);
        return Write(result, command, durationMs, index);
    }

    internal static int Write(ResultJson result, string command, long? durationMs = null, int? index = null)
    {
        CliCommandRuntime.Current.Output.WriteLine(result.ToCliJson(
            command, durationMs ?? CliCommandRuntime.Current.OperationTimer.ElapsedMilliseconds, index));
        return result.Success ? 0 : 1;
    }
}
