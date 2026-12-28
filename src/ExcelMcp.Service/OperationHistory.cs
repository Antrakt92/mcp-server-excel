using System.Security.AccessControl;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace Sbroenne.ExcelMcp.Service;

/// <summary>Optional local diagnostics. Never authorizes a retry, binds a session or restores a result.</summary>
internal sealed class OperationHistory(string directory, TimeProvider? timeProvider = null)
{
    internal const string FileName = "history-v1.json";
    private const int Capacity = 256;
    private const int MaximumBytes = 128 * 1024;
    private static readonly TimeSpan Retention = TimeSpan.FromHours(24);
    private static readonly JsonSerializerOptions Options = new()
    {
        AllowDuplicateProperties = false,
        RespectNullableAnnotations = true,
        RespectRequiredConstructorParameters = true,
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow,
        MaxDepth = 4
    };
    private readonly TimeProvider _clock = timeProvider ?? TimeProvider.System;

    internal sealed record Observation(string Status, string? Command = null, string? ObservedState = null,
        DateTimeOffset? StartedAt = null, DateTimeOffset? FinishedAt = null);

    private sealed record Entry(string Key, Guid Dispatch, string Command, string State,
        DateTimeOffset StartedAt, DateTimeOffset? FinishedAt, bool Ambiguous)
    {
        internal bool IsValid(DateTimeOffset now) =>
            Key is { Length: 64 } && Key.All(char.IsAsciiHexDigitUpper) &&
            Dispatch != Guid.Empty && OperationReceipts.Supports(Command) &&
            StartedAt.Offset == TimeSpan.Zero && StartedAt > DateTimeOffset.MinValue && StartedAt <= now &&
            (State == "pending" ? FinishedAt is null :
                State is "completed" or "failed" or "unknown" or "partially-applied" &&
                FinishedAt is { } end && end.Offset == TimeSpan.Zero && end >= StartedAt && end <= now);
    }

    internal static OperationHistory? FromEnvironment()
    {
        if (Environment.GetEnvironmentVariable("EXCELMCP_OPERATION_HISTORY") != "1")
            return null;
        var local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        return new(string.IsNullOrEmpty(local) ? "" : Path.Combine(local, "ExcelMcp", "operation-history"));
    }

    // Only the original three identifiers together select evidence. Do not retain client-supplied strings.
    private static string? Key(Guid controllerId, string sessionId, Guid operationId) =>
        controllerId != Guid.Empty && operationId != Guid.Empty && sessionId is { Length: 32 } &&
        Guid.TryParseExact(sessionId, "N", out var session) && session != Guid.Empty
            ? Convert.ToHexString(SHA256.HashData(Encoding.ASCII.GetBytes($"{controllerId:N}{sessionId}{operationId:N}")))
            : null;

    internal Observation Read(Guid controllerId, string sessionId, Guid operationId)
    {
        if (Key(controllerId, sessionId, operationId) is not { } key)
            return new("invalid");
        return WithStore(() =>
        {
            if (!CheckDirectory(create: false))
                return new Observation("missing");
            var entry = Load(_clock.GetUtcNow()).Find(row => row.Key == key);
            if (entry is null)
                return new("missing");
            return entry.Ambiguous ? new("ambiguous")
                : new("found", entry.Command, entry.State, entry.StartedAt, entry.FinishedAt);
        }, new Observation("unavailable"));
    }

    internal bool TryRecord(Guid controllerId, string sessionId, Guid operationId, Guid dispatchId,
        string command, string state, DateTimeOffset startedAt, DateTimeOffset? finishedAt)
    {
        if (Key(controllerId, sessionId, operationId) is not { } key)
            return false;
        var next = new Entry(key, dispatchId, command, state, startedAt, finishedAt, false);
        return WithStore(() =>
        {
            var now = _clock.GetUtcNow();
            if (!next.IsValid(now) || now - startedAt >= Retention)
                return false;
            if (!CheckDirectory(create: true))
                return false;
            using var writer = AcquireWriter();
            var entries = Load(_clock.GetUtcNow());
            var prior = entries.Find(row => row.Key == key);
            if (prior is not null)
            {
                // User UUIDs may be reused after the shorter live receipt retention.
                if (prior.Dispatch != dispatchId || prior.Ambiguous)
                    next = (prior.StartedAt > startedAt ? prior : next) with { Ambiguous = true };
                else if (prior.StartedAt != startedAt || prior.Command != command ||
                    (prior.FinishedAt.HasValue && prior != next))
                    return false;
                entries.Remove(prior);
            }
            if (entries.Count == Capacity)
                entries.Remove(entries.MinBy(row => row.StartedAt)!);
            entries.Add(next);
            var bytes = JsonSerializer.SerializeToUtf8Bytes(entries, Options);
            if (bytes.Length > MaximumBytes)
                return false;
            var path = Path.Combine(directory, FileName);
            // The exclusive writer owns this single staging name, including a previous interrupted write.
            var stage = path + ".tmp";
            File.Delete(stage);
            using (var file = new FileStream(stage, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                file.Write(bytes);
            File.Move(stage, path, overwrite: true);
            return true;
        }, false);
    }

    // Diagnostic storage failures must stay visible without changing the workbook's own outcome.
    private static T WithStore<T>(Func<T> access, T unavailable)
    {
        try { return access(); }
        catch (IOException) { return unavailable; }
        catch (UnauthorizedAccessException) { return unavailable; }
        catch (InvalidDataException) { return unavailable; }
        catch (JsonException) { return unavailable; }
        catch (System.Security.SecurityException) { return unavailable; }
        catch (NotSupportedException) { return unavailable; }
        catch (System.ComponentModel.Win32Exception) { return unavailable; }
    }

    private bool CheckDirectory(bool create)
    {
        if (!Path.IsPathFullyQualified(directory))
            throw new InvalidDataException("Local history directory unavailable.");
        using var identity = WindowsIdentity.GetCurrent();
        var user = identity.User ?? throw new UnauthorizedAccessException();
        if (create && !Directory.Exists(directory))
        {
            var security = new DirectorySecurity();
            security.SetAccessRuleProtection(isProtected: true, preserveInheritance: false);
            security.AddAccessRule(new FileSystemAccessRule(user, FileSystemRights.FullControl,
                InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit,
                PropagationFlags.None, AccessControlType.Allow));
            FileSystemAclExtensions.CreateDirectory(security, directory);
        }

        var folder = new DirectoryInfo(directory);
        try
        {
            if (File.GetAttributes(directory).HasFlag(FileAttributes.ReparsePoint))
                throw new UnauthorizedAccessException();
        }
        catch (DirectoryNotFoundException) { return false; }
        catch (FileNotFoundException) { return false; }
        var acl = folder.GetAccessControl(AccessControlSections.Access);
        var rules = acl.GetAccessRules(true, true, typeof(SecurityIdentifier));
        if (!acl.AreAccessRulesProtected || rules.Count != 1 || rules[0] is not FileSystemAccessRule rule ||
            rule.AccessControlType != AccessControlType.Allow || !user.Equals(rule.IdentityReference) ||
            rule.InheritanceFlags != (InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit) ||
            rule.FileSystemRights != FileSystemRights.FullControl || rule.PropagationFlags != PropagationFlags.None)
            throw new UnauthorizedAccessException();
        return true;
    }

    private FileStream AcquireWriter()
    {
        for (int attempt = 0; ; attempt++)
        {
            try
            {
                return new FileStream(Path.Combine(directory, "writer.lock"), FileMode.OpenOrCreate,
                    FileAccess.Write, FileShare.None);
            }
            catch (IOException error) when ((error.HResult & 0xFFFF) is 32 or 33 && attempt < 4)
            {
                Thread.Sleep(5);
            }
        }
    }

    private List<Entry> Load(DateTimeOffset now)
    {
        try
        {
            using var file = new FileStream(Path.Combine(directory, FileName), FileMode.Open, FileAccess.Read,
                FileShare.Read | FileShare.Delete);
            if (file.Length > MaximumBytes)
                throw new InvalidDataException("History exceeds the size limit.");
            var rows = JsonSerializer.Deserialize<List<Entry>>(file, Options);
            var seen = new HashSet<string>(StringComparer.Ordinal);
            if (rows is null || rows.Count > Capacity ||
                rows.Any(row => row is null || !row.IsValid(now) || !seen.Add(row.Key)))
                throw new InvalidDataException("Invalid history record.");
            rows.RemoveAll(row => now - row.StartedAt >= Retention);
            return rows;
        }
        catch (FileNotFoundException)
        {
            return [];
        }
    }
}
