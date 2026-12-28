using System.Globalization;
using System.Text.Json;
using System.Text.Json.Nodes;
using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

[Trait("Layer", "Service")]
[Trait("Category", "Unit")]
[Trait("Feature", "ServiceDaemon")]
[Trait("RequiresExcel", "false")]
[Trait("Speed", "Fast")]
public sealed class OperationHistoryTests : IDisposable
{
    private static readonly string[] Written = ["A1"];
    private static readonly string[] Conflicting = ["B2"];
    private readonly DirectoryInfo _root = Directory.CreateTempSubdirectory("excelmcp-history-");
    private readonly Clock _clock = new();
    private readonly Guid _controller = Guid.NewGuid();
    private readonly string _session = Guid.NewGuid().ToString("N");
    private readonly Guid _id = Guid.NewGuid();
    private readonly Guid _dispatch = Guid.NewGuid();
    private string Folder => Path.Combine(_root.FullName, "private");
    private string Snapshot => Path.Combine(Folder, OperationHistory.FileName);
    private OperationHistory History => new(Folder, _clock);

    private sealed class Clock : TimeProvider
    {
        internal DateTimeOffset Now { get; set; } = DateTimeOffset.UnixEpoch;
        public override DateTimeOffset GetUtcNow() => Now;
    }

    private JsonElement Lookup(OperationReceipts receipts, Guid? original = null)
    {
        var args = original.HasValue
            ? JsonSerializer.Serialize(new { operationId = _id, originalControllerId = original.Value })
            : JsonSerializer.Serialize(new { operationId = _id });
        var result = receipts.Lookup(args, _session);
        Assert.True(result.Success, result.ErrorMessage);
        using var document = JsonDocument.Parse(result.Result!);
        return document.RootElement.Clone();
    }

    [Theory]
    [InlineData(true, false, "partially-applied")]
    [InlineData(false, false, "partially-applied")]
    [InlineData(false, true, "unknown")]
    public void LatePatchFailuresKeepTheirOutcomeAfterRestart(bool conflict, bool unconfirmed, string state)
    {
        var active = new OperationReceipts(_clock, controllerId: _controller, history: History);
        var restarted = new OperationReceipts(_clock, controllerId: Guid.NewGuid(), history: History);
        Assert.Equal(OperationReceipts.Admission.Accepted,
            active.TryBegin(_id, "range.patch-cells", _session, out var operation));
        var progress = JsonSerializer.Serialize(new
        {
            success = false,
            errorCategory = "Conflict",
            errorMessage = "Patch conflict",
            writeReturnedAddresses = Written,
            conflictAddresses = Conflicting,
            unconfirmedAddress = unconfirmed ? "B2" : null
        });
        active.Complete(operation, conflict
            ? new ServiceResponse { Success = true, Result = progress }
            : new ServiceResponse { Success = false, ErrorCategory = "ComInterop", ErrorMessage = "Interrupted", PartialState = progress });
        Assert.Equal(state, Lookup(active).GetProperty("state").GetString());
        var recovered = Lookup(restarted, _controller);
        Assert.Equal("unknown", recovered.GetProperty("state").GetString());
        Assert.Equal(state, recovered.GetProperty("historicalEvidence").GetProperty("observedState").GetString());
        Assert.DoesNotContain("B2", recovered.GetRawText(), StringComparison.Ordinal);
    }

    [Fact]
    public void RestartOnlyReturnsDiagnosticMetadataForAnExplicitOriginalController()
    {
        var initial = new OperationReceipts(_clock, controllerId: _controller, history: History);
        var restarted = new OperationReceipts(_clock, controllerId: Guid.NewGuid(), history: History);
        Assert.Equal(OperationReceipts.Admission.Accepted, initial.TryBegin(_id, "vba.invoke", _session, out var operation));
        initial.RecordRequestedProcedure(operation, """{"procedureName":"PrivateModule.PrivateName"}""");
        Assert.True(Lookup(initial).GetProperty("historyRecorded").GetBoolean());
        var pending = Lookup(restarted, _controller);
        Assert.Equal("unknown", pending.GetProperty("state").GetString());
        Assert.Equal("pending", pending.GetProperty("historicalEvidence").GetProperty("observedState").GetString());

        _clock.Now += TimeSpan.FromSeconds(1);
        initial.Publish(operation, "completed", """{"value":"private-result"}""");
        var live = Lookup(initial, _controller);
        Assert.True(live.GetProperty("historyRecorded").GetBoolean());
        Assert.Equal("private-result", live.GetProperty("result").GetProperty("value").GetString());
        Assert.False(Lookup(restarted).TryGetProperty("historicalEvidence", out _));
        var stored = File.ReadAllText(Snapshot);
        foreach (var text in new[] { "PrivateModule", "private-result", _session, _id.ToString("N"), _controller.ToString("N") })
            Assert.DoesNotContain(text, stored, StringComparison.Ordinal);

        // A current receipt with the same operation UUID must not masquerade as the old one.
        Assert.Equal(OperationReceipts.Admission.Accepted,
            restarted.TryBegin(_id, "table.append", _session, out _));
        Assert.Equal("table.append", Lookup(restarted).GetProperty("command").GetString());
        var recovered = Lookup(restarted, _controller);
        Assert.Equal("unknown", recovered.GetProperty("state").GetString());
        Assert.False(recovered.TryGetProperty("result", out _));
        var evidence = recovered.GetProperty("historicalEvidence");
        Assert.Equal("found", evidence.GetProperty("status").GetString());
        Assert.Equal("completed", evidence.GetProperty("observedState").GetString());
        Assert.Equal("vba.invoke", evidence.GetProperty("command").GetString());
        Assert.Equal(DateTimeOffset.UnixEpoch, evidence.GetProperty("startedAt").GetDateTimeOffset());
        Assert.Equal(_clock.Now, evidence.GetProperty("finishedAt").GetDateTimeOffset());

        var disabled = new OperationReceipts(_clock, controllerId: Guid.NewGuid());
        Assert.Equal("disabled", Lookup(disabled, _controller).GetProperty("historicalEvidence").GetProperty("status").GetString());
    }

    [Fact]
    public void AllIdentifiersMustMatchAndASecondDispatchIsAmbiguous()
    {
        Assert.Equal("missing", History.Read(_controller, _session, _id).Status);
        Assert.False(Directory.Exists(Folder));
        Assert.True(Record());
        Assert.Equal("missing", History.Read(Guid.NewGuid(), _session, _id).Status);
        Assert.Equal("missing", History.Read(_controller, Guid.NewGuid().ToString("N"), _id).Status);
        Assert.Equal("missing", History.Read(_controller, _session, Guid.NewGuid()).Status);
        Assert.Equal("invalid", History.Read(Guid.Empty, _session, _id).Status);
        Assert.Equal("invalid", History.Read(_controller, "workbook-path", _id).Status);
        Assert.Equal("invalid", History.Read(_controller, _session, Guid.Empty).Status);
        Assert.True(History.TryRecord(_controller, _session, _id, Guid.NewGuid(), "session.save", "pending", _clock.Now, null));
        Assert.True(Record());
        Assert.Equal(new OperationHistory.Observation("ambiguous"), History.Read(_controller, _session, _id));
    }

    [Fact]
    public void InvalidStatesAndOutOfOrderWritesCannotOverwriteEvidence()
    {
        Assert.False(History.TryRecord(_controller, _session, _id, Guid.Empty, "session.save", "pending", _clock.Now, null));
        Assert.False(History.TryRecord(_controller, _session, _id, _dispatch, "not-a-command", "pending", _clock.Now, null));
        Assert.False(History.TryRecord(_controller, _session, _id, _dispatch, "session.save", "secret", _clock.Now, _clock.Now));
        Assert.False(History.TryRecord(_controller, _session, _id, _dispatch, "session.save", "completed", _clock.Now, null));
        Assert.False(History.TryRecord(_controller, _session, _id, _dispatch, "session.save", "failed", _clock.Now, _clock.Now.AddSeconds(-1)));
        Assert.False(History.TryRecord(_controller, _session, _id, _dispatch, "session.save", "pending", _clock.Now.AddSeconds(1), null));
        Assert.False(Directory.Exists(Folder));
        Assert.True(Record());
        Assert.False(History.TryRecord(_controller, _session, _id, _dispatch, "session.save", "pending", _clock.Now, null));
        Assert.Equal("completed", History.Read(_controller, _session, _id).ObservedState);
    }

    [Fact]
    public void ExpiredRowsAreInvisibleAndPrunedAtTheNextWrite()
    {
        Assert.True(Record());
        _clock.Now += TimeSpan.FromHours(24);
        Assert.Equal("missing", History.Read(_controller, _session, _id).Status);
        Assert.True(History.TryRecord(_controller, _session, Guid.NewGuid(), Guid.NewGuid(), "session.save", "pending", _clock.Now, null));
        using var json = JsonDocument.Parse(File.ReadAllText(Snapshot));
        Assert.Equal(1, json.RootElement.GetArrayLength());
        Assert.DoesNotContain(_dispatch.ToString("D"), json.RootElement.GetRawText(), StringComparison.Ordinal);
    }

    [Fact]
    public void FullJournalEvictsTheOldestStartAndRejectsAnOversizedRecordCount()
    {
        Assert.True(Record());
        var rows = JsonNode.Parse(File.ReadAllText(Snapshot))!.AsArray();
        var oldest = rows[0]!.DeepClone();
        _clock.Now += TimeSpan.FromMinutes(1);
        // Seed an otherwise valid full snapshot without hundreds of file replacements.
        for (int i = 1; i < 256; i++)
        {
            var row = oldest.DeepClone();
            row["Key"] = i.ToString("X64", CultureInfo.InvariantCulture);
            row["Dispatch"] = Guid.NewGuid();
            row["StartedAt"] = _clock.Now;
            row["FinishedAt"] = _clock.Now;
            rows.Insert(0, row);
        }
        File.WriteAllText(Snapshot, rows.ToJsonString());
        Assert.Equal("completed", History.Read(_controller, _session, _id).ObservedState);

        var latest = Guid.NewGuid();
        _clock.Now += TimeSpan.FromMinutes(1);
        Assert.True(History.TryRecord(_controller, _session, latest, Guid.NewGuid(), "session.save", "pending", _clock.Now, null));
        Assert.Equal("missing", History.Read(_controller, _session, _id).Status);
        Assert.Equal("pending", History.Read(_controller, _session, latest).ObservedState);
        var retained = JsonNode.Parse(File.ReadAllText(Snapshot))!.AsArray();
        Assert.Equal(256, retained.Count);
        retained.Add(oldest);
        File.WriteAllText(Snapshot, retained.ToJsonString());
        Assert.True(new FileInfo(Snapshot).Length < 128 * 1024);
        Assert.Equal("unavailable", History.Read(_controller, _session, latest).Status);
        Assert.False(Record());
    }

    [Fact]
    public void LockedSnapshotIsUnavailableRatherThanMissing()
    {
        Assert.True(Record());
        using (var locked = File.Open(Snapshot, FileMode.Open, FileAccess.Read, FileShare.None))
        {
            Assert.Equal(new OperationHistory.Observation("unavailable"), History.Read(_controller, _session, _id));
            Assert.False(Record());
        }
        Assert.Equal("completed", History.Read(_controller, _session, _id).ObservedState);
    }

    [Theory]
    [InlineData("FinishedAt", "not-a-timestamp")]
    [InlineData("FinishedAt", "1969-12-31T23:59:59Z")]
    [InlineData("FinishedAt", "1970-01-01T00:00:01Z")]
    [InlineData("StartedAt", "1970-01-01T01:00:00+01:00")]
    public void InvalidRecordedTimeCannotConvertAFailedOperationToSuccess(string field, string invalidTime)
    {
        Assert.True(Record());
        var rows = JsonNode.Parse(File.ReadAllText(Snapshot))!.AsArray();
        rows[0]![field] = invalidTime;
        File.WriteAllText(Snapshot, rows.ToJsonString());

        var live = new OperationReceipts(_clock, controllerId: _controller, history: History);
        Assert.Equal(OperationReceipts.Admission.Accepted, live.TryBegin(_id, "session.save", _session, out var operation));
        live.Complete(operation, new ServiceResponse { Success = false, ErrorCategory = "Conflict", ErrorMessage = "Save failed." });
        var result = Lookup(live);
        Assert.Equal("failed", result.GetProperty("state").GetString());
        Assert.False(result.GetProperty("historyRecorded").GetBoolean());
        var restarted = new OperationReceipts(_clock, controllerId: Guid.NewGuid(), history: History);
        var previous = Lookup(restarted, _controller);
        Assert.Equal("unknown", previous.GetProperty("state").GetString());
        Assert.False(previous.TryGetProperty("result", out _));
        var evidence = previous.GetProperty("historicalEvidence");
        Assert.Equal("unavailable", evidence.GetProperty("status").GetString());
        Assert.False(evidence.TryGetProperty("observedState", out var state) && state.ValueKind == JsonValueKind.String);
    }

    [Theory]
    [InlineData("truncated")]
    [InlineData("oversized")]
    [InlineData("duplicate")]
    [InlineData("invalid-state")]
    public void CorruptOrOversizedJournalDoesNotModifyLiveCompletionOrTheFile(string fault)
    {
        Assert.True(Record());
        var content = File.ReadAllText(Snapshot);
        var invalid = fault switch
        {
            "truncated" => content[..^1],
            "oversized" => new string(' ', 128 * 1024) + "[]",
            "duplicate" => "[" + content[1..^1] + "," + content[1..^1] + "]",
            _ => content.Replace("completed", "not-a-state", StringComparison.Ordinal)
        };
        File.WriteAllText(Snapshot, invalid);
        Assert.Equal("unavailable", History.Read(_controller, _session, _id).Status);
        var receipts = new OperationReceipts(_clock, controllerId: _controller, history: History);
        Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(_id, "session.save", _session, out var operation));
        receipts.Publish(operation, "completed", """{"saved":true}""");
        var result = Lookup(receipts);
        Assert.Equal("completed", result.GetProperty("state").GetString());
        Assert.True(result.GetProperty("result").GetProperty("saved").GetBoolean());
        Assert.False(result.GetProperty("historyRecorded").GetBoolean());
        Assert.Equal(invalid, File.ReadAllText(Snapshot));
    }

    [Fact]
    public void ConcurrentWriterAndInterruptedStageNeverReplaceTheCommittedSnapshot()
    {
        Assert.True(Record());
        var stage = Snapshot + ".tmp";
        File.WriteAllText(stage, "interrupted");
        using (var writer = File.Open(Path.Combine(Folder, "writer.lock"), FileMode.Open, FileAccess.Write, FileShare.None))
        {
            Assert.False(Record());
            Assert.Equal("completed", History.Read(_controller, _session, _id).ObservedState);
            Assert.Equal("interrupted", File.ReadAllText(stage));
        }
        Assert.True(Record());
        Assert.False(File.Exists(stage));
        Assert.Equal("completed", History.Read(_controller, _session, _id).ObservedState);
    }

    private bool Record() =>
        History.TryRecord(_controller, _session, _id, _dispatch, "session.save", "completed", _clock.Now, _clock.Now);

    public void Dispose() => _root.Delete(recursive: true);
}
