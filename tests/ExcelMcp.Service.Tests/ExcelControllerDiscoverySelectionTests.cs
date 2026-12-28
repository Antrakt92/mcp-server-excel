using System.Diagnostics;
using System.Reflection;
using System.Text.Json;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Service.Rpc;
using Sbroenne.ExcelMcp.Service.Workers;
using StreamJsonRpc;
using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

public sealed partial class ExcelControllerTests
{
    private static void AssertControllerBuild(JsonElement inventory)
    {
        // The in-process test controller must identify Service, never the test runner.
        var assembly = typeof(ExcelController).Assembly;
        var parts = assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()!.InformationalVersion.Split('+');
        var build = inventory.GetProperty("controllerBuild");
        Assert.Equal("service", build.GetProperty("host").GetString());
        Assert.Equal(parts[0], build.GetProperty("version").GetString());
        var expectedCommit = parts.Length == 2 && parts[1].Length == 40 && parts[1].All(char.IsAsciiHexDigit)
            ? parts[1] : null;
        Assert.Equal(expectedCommit, build.GetProperty("sourceCommit").GetString());
        Assert.Equal(["host", "sourceCommit", "version"],
            build.EnumerateObject().Select(property => property.Name).Order(StringComparer.Ordinal).ToArray());
    }

    [Theory]
    [InlineData(null)]
    [InlineData("5.1.0")]
    [InlineData("5.1.0+1234567")]
    [InlineData("5.1.0+local+0123456789abcdef0123456789abcdef01234567")]
    [InlineData("5.1.0+0123456789abcdef0123456789abcdef0123456g")]
    public void Controller_BuildOmitsUnknownMetadata(string? informational)
    {
        Assert.Null(ControllerBuild.ReadCommit(informational));
        using var json = JsonDocument.Parse(JsonSerializer.Serialize(
            new ControllerBuild("service", "5.1.0", null), ServiceProtocol.JsonOptions));
        Assert.Equal(JsonValueKind.Null, json.RootElement.GetProperty("sourceCommit").ValueKind);
    }

    [Fact]
    public void Controller_BuildPreservesFullRevision()
    {
        const string revision = "0123456789abcdef0123456789abcdef01234567";
        Assert.Equal(revision, ControllerBuild.ReadCommit("5.1.0+" + revision));
    }

    [Fact(Timeout = 15000)]
    public Task Controller_InventoryIdentifiesOneControllerAcrossListAndIncompleteDiscovery() =>
        WithDiscoveryWorkerAsync(retained: true, async (controller, worker) =>
        {
            static async Task<Guid> ReadIdAsync(ExcelController source)
            {
                var response = await source.ProcessAsync(new ServiceRequest { Command = "session.list" });
                Assert.True(response.Success, response.ErrorMessage);
                using var result = JsonDocument.Parse(response.Result!);
                AssertControllerBuild(result.RootElement);
                return result.RootElement.GetProperty("controllerId").GetGuid();
            }

            var id = await ReadIdAsync(controller);
            Assert.NotEqual(Guid.Empty, id);
            var discovery = await ReadDiscoveryAsync(controller);
            AssertControllerBuild(discovery);
            Assert.Equal(id, discovery.GetProperty("controllerId").GetGuid());
            worker.Complete = false;
            var partial = await ReadDiscoveryAsync(controller);
            AssertControllerBuild(partial);
            Assert.False(partial.GetProperty("complete").GetBoolean());
            Assert.Equal(id, partial.GetProperty("controllerId").GetGuid());
            Assert.Equal(id, await ReadIdAsync(controller));

            using var other = new ExcelController(launcher: Launcher);
            Assert.NotEqual(id, await ReadIdAsync(other));
        });

    [Theory(Timeout = 15000)]
    [InlineData(true, false, false)]
    [InlineData(false, false, true)]
    [InlineData(true, true, true)]
    public Task Controller_DiscoveryReportsMissingWindowOnlyForLiveOwnedExcel(
        bool ownsExcel, bool reusedExcelPid, bool expectedComplete) =>
        WithDiscoveryWorkerAsync(retained: true, async (controller, worker) =>
        {
            // Excel can still be running after a macro closes its last document window.
            RunningExcelWindows.FindHookForTests = () => new RunningExcelWindows.Discovery([], []);
            var result = await ReadDiscoveryAsync(controller);
            Assert.Equal(expectedComplete, result.GetProperty("complete").GetBoolean());
            Assert.Empty(result.GetProperty("workbooks").EnumerateArray());
            var errors = result.GetProperty("errors").EnumerateArray();
            if (expectedComplete)
                Assert.Empty(errors);
            else
            {
                var error = Assert.Single(errors);
                Assert.Equal(WorkerProcess.Current.ProcessId, error.GetProperty("processId").GetInt32());
                var message = error.GetProperty("message").GetString();
                Assert.Contains("no discoverable workbook window", message, StringComparison.Ordinal);
                Assert.Contains("original controller", message, StringComparison.Ordinal);
            }
            Assert.Equal(0, worker.ClaimCalls);
            Assert.Equal(0, worker.AttachCalls);
        }, ownsExcel: ownsExcel, reusedExcelPid: reusedExcelPid);

    [Fact(Timeout = 15000)]
    public Task Controller_DiscoveryExposesRetainedSessionOnlyAfterAttaching() =>
        WithDiscoveryWorkerAsync(retained: true, async (controller, worker) =>
        {
            var discovered = await ReadDiscoveryAsync(controller);
            Assert.True(discovered.GetProperty("complete").GetBoolean());
            var workbook = discovered.GetProperty("workbooks")[0];
            Assert.False(workbook.TryGetProperty("sessionId", out _));

            var attached = await AttachDiscoverySelectionAsync(controller);
            Assert.True(attached.Success, attached.ErrorMessage);
            Assert.Equal(DiscoveryWorker.SessionId, attached.SessionId);
            Assert.Equal(1, worker.AttachCalls);
            var rechecked = await ReadDiscoveryAsync(controller);
            Assert.Equal(DiscoveryWorker.SessionId,
                rechecked.GetProperty("workbooks")[0].GetProperty("sessionId").GetString());
        });

    [Fact(Timeout = 15000)]
    public Task Controller_DiscoveryRetiresAbsentSelectionOnlyAfterCompleteInspection() =>
        WithDiscoveryWorkerAsync(retained: false, async (controller, worker) =>
        {
            Assert.Equal(1, (await ReadDiscoveryAsync(controller)).GetProperty("workbooks").GetArrayLength());
            worker.IncludeWorkbook = false;
            worker.Complete = false;
            Assert.False((await ReadDiscoveryAsync(controller)).GetProperty("complete").GetBoolean());
            var partial = await AttachDiscoverySelectionAsync(controller);
            Assert.False(partial.Success);
            Assert.Equal("Selection is no longer open.", partial.ErrorMessage);
            Assert.Equal(1, worker.AttachCalls);

            worker.Complete = true;
            var complete = await ReadDiscoveryAsync(controller);
            Assert.True(complete.GetProperty("complete").GetBoolean());
            Assert.Empty(complete.GetProperty("workbooks").EnumerateArray());
            var expired = await AttachDiscoverySelectionAsync(controller);
            Assert.False(expired.Success);
            Assert.Equal("Unknown open-workbook selection. Discover open workbooks first.", expired.ErrorMessage);
            Assert.Equal(1, worker.AttachCalls);
        });

    [Fact(Timeout = 15000)]
    public Task Controller_DiscoveryDoesNotReplaceNewerAttachmentWithOlderReply() =>
        WithDiscoveryWorkerAsync(retained: false, async (controller, worker) =>
        {
            var first = await ReadDiscoveryAsync(controller);
            Assert.False(first.GetProperty("workbooks")[0].TryGetProperty("sessionId", out _));
            var entered = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            worker.BeforeDiscoveryReply = async () =>
            {
                entered.TrySetResult();
                await release.Task;
            };
            var discovery = ReadDiscoveryAsync(controller);
            try
            {
                await entered.Task.WaitAsync(TimeSpan.FromSeconds(3));
                var attached = await AttachDiscoverySelectionAsync(controller);
                Assert.True(attached.Success, attached.ErrorMessage);
                Assert.Equal(DiscoveryWorker.SessionId, attached.SessionId);
            }
            finally
            {
                release.TrySetResult();
            }

            var newer = await discovery;
            Assert.Equal(DiscoveryWorker.SessionId,
                newer.GetProperty("workbooks")[0].GetProperty("sessionId").GetString());
        });

    [Theory(Timeout = 15000)]
    [InlineData(true, "another running ExcelMcp controller", "Reuse the owning CLI daemon or MCP connection")]
    [InlineData(false, "a different ExcelMcp build", "Use the connection that owns the worker")]
    public async Task Controller_DiscoveryRefusesForeignLiveControllerOrMismatchedBuild(
        bool foreignController, string expectedReason, string expectedNextStep)
    {
        using var owner = foreignController
            ? Process.Start(new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "cmd.exe"),
                "/d /q /c set /p \"unused=\"")
            {
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardInput = true
            })
            : null;
        Assert.False(foreignController && owner is null);
        try
        {
            WorkerProcess? controllerIdentity = owner is null ? null : WorkerProcess.From(owner);
            await WithDiscoveryWorkerAsync(retained: true, async (controller, worker) =>
            {
                var discovered = await ReadDiscoveryAsync(controller);
                Assert.False(discovered.GetProperty("complete").GetBoolean());
                Assert.Empty(discovered.GetProperty("workbooks").EnumerateArray());
                var error = Assert.Single(discovered.GetProperty("errors").EnumerateArray());
                Assert.Equal(WorkerProcess.Current.ProcessId, error.GetProperty("processId").GetInt32());
                var message = error.GetProperty("message").GetString();
                Assert.Contains("Discovery skipped this Excel instance", message, StringComparison.Ordinal);
                Assert.Contains(expectedReason, message, StringComparison.Ordinal);
                Assert.Contains(expectedNextStep, message, StringComparison.Ordinal);
                Assert.Contains("continue using their existing session IDs", message, StringComparison.Ordinal);

                var attached = await AttachDiscoverySelectionAsync(controller);
                Assert.False(attached.Success);
                Assert.Equal("InvalidInput", attached.ErrorCategory);
                Assert.Equal("Unknown open-workbook selection. Discover open workbooks first.", attached.ErrorMessage);
                Assert.Equal(0, worker.ClaimCalls);
                Assert.Equal(0, worker.AttachCalls);
            }, registeredController: controllerIdentity, registeredBuild: foreignController ? null : "different-build");
            if (owner is not null)
                Assert.False(owner.HasExited);
        }
        finally
        {
            if (owner is not null)
            {
                owner.StandardInput.Close();
                await owner.WaitForExitAsync().WaitAsync(TimeSpan.FromSeconds(4));
            }
        }
    }

    private static async Task<JsonElement> ReadDiscoveryAsync(ExcelController controller)
    {
        var result = await controller.ProcessAsync(new ServiceRequest { Command = "session.discover" });
        Assert.True(result.Success, result.ErrorMessage);
        using var json = JsonDocument.Parse(result.Result!);
        return json.RootElement.Clone();
    }

    private static Task<ServiceResponse> AttachDiscoverySelectionAsync(ExcelController controller) =>
        controller.ProcessAsync(new ServiceRequest
        {
            Command = "session.attach",
            Args = """{"workbookId":"selection"}"""
        });

    private static async Task WithDiscoveryWorkerAsync(bool retained, Func<ExcelController, DiscoveryWorker, Task> run,
        WorkerProcess? registeredController = null, string? registeredBuild = null,
        bool ownsExcel = true, bool reusedExcelPid = false)
    {
        var directory = Directory.CreateTempSubdirectory("excelmcp-discovery-selection-");
        var registry = new WorkerRegistry(directory.FullName);
        var process = WorkerProcess.Current;
        var native = new ExcelProcessIdentity(process.ProcessId, process.StartedAtUtcFileTime);
        var previous = process with { StartedAtUtcFileTime = process.StartedAtUtcFileTime - 1 };
        var registration = new WorkerRegistration($"excelmcp-worker-{Guid.NewGuid():N}", process,
            registeredController ?? previous, "previous", registeredBuild ?? WorkerRegistry.Build,
            reusedExcelPid ? native with { StartedAtUtcFileTime = native.StartedAtUtcFileTime - 1 } : native,
            OwnsExcel: ownsExcel);
        var target = new DiscoveryWorker(registration, Path.Combine(directory.FullName, "book.xlsx"), retained);
        registry.Write(registration);
        var launcher = registeredController is not null || registeredBuild is not null
            ? new ProductProcessLauncher(Path.Combine(directory.FullName, "must-not-launch.exe"), [])
            : Launcher;
        using var controller = new ExcelController(launcher: launcher, registry: registry);
        await StopNativeObservationPollingAsync(controller);
        using var host = new DaemonHost(registration.PipeName, pipe => new JsonRpc(pipe, pipe, target),
            maximumConnections: 8);
        var listener = host.RunAsync(registration.PipeName);
        RunningExcelWindows.FindHookForTests = () => new RunningExcelWindows.Discovery(
            [new RunningExcelWindows.ApplicationWindow(nint.Zero, native)], []);
        try
        {
            await run(controller, target);
        }
        finally
        {
            RunningExcelWindows.FindHookForTests = null;
            await controller.ShutdownAsync();
            host.RequestShutdown();
            await listener.WaitAsync(TimeSpan.FromSeconds(3));
            registry.Remove(registration.PipeName);
            directory.Delete();
        }
    }

    private sealed class DiscoveryWorker(WorkerRegistration registration, string path, bool attached) : IExcelWorkerRpc
    {
        internal const string SessionId = "worker-session";
        private long _revision;
        internal bool IncludeWorkbook { get; set; } = true;
        internal bool Complete { get; set; } = true;
        internal Func<Task>? BeforeDiscoveryReply { get; set; }
        internal int ClaimCalls { get; private set; }
        internal int AttachCalls { get; private set; }

        public Task<WorkerSnapshot> ClaimAsync(WorkerClaim claim, CancellationToken cancellationToken = default)
        {
            ClaimCalls++;
            registration = registration with { Controller = claim.Controller, Generation = claim.Generation };
            return Task.FromResult(Snapshot());
        }

        public Task<WorkerSnapshot> SnapshotAsync(string generation, CancellationToken cancellationToken = default) =>
            Task.FromResult(Snapshot());

        public async Task<WorkerExecution> ExecuteAsync(WorkerCall call, CancellationToken cancellationToken = default)
        {
            if (call.Request.Command == "session.discover")
            {
                OpenWorkbookInfo[] workbooks = IncludeWorkbook
                    ? [new("selection", "book.xlsx", attached ? path : null, registration.Worker.ProcessId, true, false,
                        attached ? SessionId : null)] : [];
                WorkbookDiscoveryError[] errors = Complete ? [] : [new(registration.Worker.ProcessId, "Incomplete fixture inspection.")];
                var execution = new WorkerExecution(new ServiceResponse
                {
                    Success = true,
                    Result = JsonSerializer.Serialize(new { workbooks, errors, complete = Complete }, ServiceProtocol.JsonOptions)
                }, true, Snapshot());
                if (BeforeDiscoveryReply is { } wait)
                    await wait();
                return execution;
            }

            Assert.Equal("session.attach", call.Request.Command);
            AttachCalls++;
            if (!IncludeWorkbook)
                return new(ExcelWorkerHost.Failure(call.Request, "InvalidInput", "Selection is no longer open."), false, Snapshot());
            attached = true;
            return new(new ServiceResponse { Success = true, SessionId = SessionId }, true, Snapshot());
        }

        public Task<ServiceResponse?> ObserveLateCompletionAsync(string generation, string operationId,
            CancellationToken cancellationToken = default) => Task.FromResult<ServiceResponse?>(null);

        public Task<WorkerRelease> ReleaseAsync(string generation, bool onlyIfEmpty, CancellationToken cancellationToken = default)
        {
            attached = false;
            registration = registration with { ReleaseConfirmed = true };
            return Task.FromResult(new WorkerRelease(new ServiceResponse { Success = true }, Snapshot()));
        }

        private WorkerSnapshot Snapshot()
        {
            SessionDescriptor[] sessions = attached ? [new(SessionId, path)] : [];
            var list = new ServiceResponse
            {
                Success = true,
                Result = JsonSerializer.Serialize(new { sessions }, ServiceProtocol.JsonOptions)
            };
            var owners = new Dictionary<string, IReadOnlyList<string>>();
            if (attached)
                owners.Add(SessionId, [path]);
            return new WorkerSnapshot(registration, sessions, list, null, null, owners,
                Revision: Interlocked.Increment(ref _revision));
        }
    }
}
