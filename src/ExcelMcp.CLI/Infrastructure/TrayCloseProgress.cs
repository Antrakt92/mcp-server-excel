using System.Text.Json;
using System.Text.Json.Nodes;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Service;

namespace Sbroenne.ExcelMcp.CLI.Infrastructure;

/// <summary>One tray decision can close several sessions before a later close fails or exit interrupts it.</summary>
internal sealed class TrayCloseProgress(IReadOnlyList<SessionDescriptor> snapshot)
{
    // Only the UI updates progress. Shutdown reads one immutable snapshot on a background thread.
    private volatile string? _shutdownSnapshot;
    private string? _details;
    private string? _notice;
    private int _alreadyClosed;
    private int _saved;

    internal int Closed { get; private set; }
    internal bool HasWarnings => _notice is not null;
    internal string WithNotice(string message) => Join(message, _notice)!;
    internal string? ShutdownReport(string? serviceReport) => Join(_shutdownSnapshot, serviceReport);

    private static string? Join(string? earlier, string? later) =>
        earlier is null ? later : later is null ? earlier : earlier + Environment.NewLine + later;

    internal SessionDescriptor[] OwnedSessions() => snapshot.Where(session => !session.IsAttached).ToArray();
    internal string Name(SessionDescriptor session) => Name(session, snapshot);

    internal static string Name(SessionDescriptor session, IReadOnlyList<SessionDescriptor> sessions)
    {
        static string FileName(SessionDescriptor item) =>
            item.WorkbookName ?? Path.GetFileName(item.FilePath) ?? item.SessionId;
        static string? Folder(SessionDescriptor item) => Path.GetFileName(Path.GetDirectoryName(item.FilePath));

        var name = FileName(session);
        var others = sessions.Where(other => other.SessionId != session.SessionId &&
            string.Equals(FileName(other), name, StringComparison.OrdinalIgnoreCase)).ToArray();
        if (others.Length != 0)
        {
            var folder = Folder(session);
            if (!string.IsNullOrEmpty(folder))
                name += $" — {folder}";
            if (string.IsNullOrEmpty(folder) || others.Any(other =>
                string.Equals(Folder(other), folder, StringComparison.OrdinalIgnoreCase)))
                name += $" [{session.SessionId}]";
        }
        return session.IsAttached ? $"{name} (attached)" : name;
    }

    internal void Begin(string sessionId, int remaining) =>
        _shutdownSnapshot = Join(_details,
            $"Session {sessionId} close pending. Outcome unknown. Explicit closes still in queue, {remaining} not attempted.");

    internal void Record(SessionDescriptor session, bool save, ServiceResponse reply, int remaining)
    {
        var (response, unknown) = reply.ReadCompletion();
        var result = response.ReadCommandResult("session.close", requestSessionId: session.SessionId, closeWithSave: save);
        var data = result.Data as JsonObject;
        var confirmed = result.Success && !unknown;
        var saved = confirmed && data?["saved"]?.GetValueKind() == JsonValueKind.True;
        var outcome = saved ? "saved and closed" : confirmed ? "closed without saving" : "close not confirmed";
        if (result.Warnings is JsonArray items)
        {
            foreach (var warning in items)
            {
                var item = warning as JsonObject;
                var reason = item?["code"]?.ToString() switch
                {
                    "ExcelExitAbnormal" => "Excel exited abnormally",
                    "ExcelExitUnverified" => "Excel exit code unverified",
                    _ => "Excel reported a close warning"
                };
                var process = item?["nativeProcess"] is JsonObject native
                    ? $" (PID {native["processId"]}, start {native["startedAtUtcFileTime"]}, code {native["exitCodeHex"]?.ToString() ?? "unknown"})"
                    : "";
                _notice = Join(_notice, $"{Name(session)}. {reason}. Check the workbook.");
                _details = Join(_details, $"Session {session.SessionId} {outcome}. {reason}{process}. Check the workbook.");
            }
        }

        var recordingFailed = !ReferenceEquals(response, reply);
        if (!confirmed || recordingFailed)
            _details = Join(_details, $"Session {session.SessionId} {outcome}." + (recordingFailed ? " Recording failed." : ""));
        _shutdownSnapshot = remaining == 0 ? _details : Join(_details, $"Explicit closes interrupted, {remaining} not attempted.");
        if (!confirmed)
        {
            var initial = result.PartialState?["initialSaveConfirmed"]?.GetValueKind() == JsonValueKind.True;
            var failure = result.Error?["message"]?.ToString() ?? "Excel did not confirm the close.";
            throw new InvalidOperationException(initial ? $"Initial save confirmed. Close not confirmed. {failure}" : failure);
        }
        if (data?["message"]?.ToString() == ExcelMcpService.AlreadyClosedMessage)
            _alreadyClosed++;
        if (saved)
            _saved++;
        Closed++;
        if (recordingFailed)
            throw new InvalidOperationException($"Session {outcome}. Recording the result failed. Do not repeat this operation.");
    }

    internal string Summary()
    {
        var subject = Closed == 1 ? "Session" : $"{Closed} sessions";
        if (_alreadyClosed != 0)
            return $"{Closed} closed ({_alreadyClosed} already closed). Excel confirmed {_saved} saved.";
        return _saved == Closed ? $"{subject} saved and closed." : $"{subject} closed without saving.";
    }
}
