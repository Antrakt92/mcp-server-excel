using System.Diagnostics;
using System.IO.Pipes;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Text.Json;
using Sbroenne.ExcelMcp.CLI.Infrastructure;
using Sbroenne.ExcelMcp.CLI.Tests.Helpers;
using Sbroenne.ExcelMcp.Service;
using Sbroenne.ExcelMcp.Service.Workers;
using StreamJsonRpc;
using Xunit;
using Xunit.Abstractions;

namespace Sbroenne.ExcelMcp.CLI.Tests.Integration;

/// <summary>
/// Integration tests for the CLI daemon process (excelcli service run).
/// Verifies the daemon starts, accepts pipe connections, and shuts down cleanly.
/// These tests do NOT require Excel — they validate daemon infrastructure.
/// Uses a test-specific pipe name to avoid conflicting with ServiceFixture.
/// </summary>
[Trait("Layer", "CLI")]
[Trait("Category", "Integration")]
[Trait("Feature", "ServiceDaemon")]
[Trait("RequiresExcel", "false")]
[Trait("AdapterTestKind", "System")]
[Trait("Speed", "Medium")]
public sealed class CliDaemonTests(ITestOutputHelper output) : CliDaemonTestBase(output)
{
    [Fact]
    public async Task ServiceStart_AutoStartsDaemonAndAcceptsConnections()
    {
        using var startProcess = new Process
        {
            StartInfo = new ProcessStartInfo
            {
                FileName = CliProcessHelper.GetExePath(),
                Arguments = "-q service start",
                UseShellExecute = false,
                CreateNoWindow = true,
                WorkingDirectory = Path.GetDirectoryName(CliProcessHelper.GetExePath())!
            }
        };
        foreach (var (key, value) in TestEnv)
        {
            startProcess.StartInfo.Environment[key] = value;
        }

        startProcess.Start();
        var exited = startProcess.WaitForExit(20000);
        Assert.True(exited, "service start should exit promptly after spawning the daemon");
        Assert.Equal(0, startProcess.ExitCode);

        var (statusResult, statusJson) = await CliProcessHelper.RunJsonAsync("service status", environmentVariables: TestEnv);
        _output.WriteLine($"Status response: {statusResult.Stdout}");

        Assert.Equal(0, statusResult.ExitCode);
        Assert.True(statusJson.RootElement.GetProperty("data").GetProperty("running").GetBoolean());

        var processId = statusJson.RootElement.GetProperty("data").GetProperty("processId").GetInt32();
        _daemonProcess = Process.GetProcessById(processId);
    }

    [Fact]
    public async Task ServiceStart_AutoStartsFromManagedToolWithoutApphost()
    {
        var directory = Directory.CreateTempSubdirectory("excelcli managed tool ");
        var entryPoint = Path.Combine(directory.FullName, "excelcli.dll");
        var dotnet = Path.GetFullPath(Path.Combine(RuntimeEnvironment.GetRuntimeDirectory(), "..", "..", "..", "dotnet.exe"));
        var environment = TestEnv;
        environment["EXCELMCP_TELEMETRY_MODE"] = "off";

        Task<CliResult> RunManagedCliAsync(string action)
        {
            var start = new ProcessStartInfo(dotnet)
            {
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                WorkingDirectory = directory.FullName
            };
            foreach (var argument in new[] { entryPoint, "-q", "service", action })
                start.ArgumentList.Add(argument);
            foreach (var (key, value) in environment)
                start.Environment[key] = value;
            return CliProcessHelper.RunProcessAsync(start, $"managed CLI service {action}", 30000, environment);
        }

        var failure = await Record.ExceptionAsync(async () =>
        {
            var source = Path.GetDirectoryName(CliProcessHelper.GetExePath())!;
            var files = Directory.EnumerateFiles(source, "*.dll")
                .Concat(Directory.EnumerateFiles(source, "excelcli.*.json"))
                .Concat(Directory.EnumerateFiles(Path.Combine(source, "runtimes"), "*", SearchOption.AllDirectories));
            foreach (var path in files)
            {
                var destination = Path.Combine(directory.FullName, Path.GetRelativePath(source, path));
                Directory.CreateDirectory(Path.GetDirectoryName(destination)!);
                File.Copy(path, destination);
            }
            Assert.False(File.Exists(Path.ChangeExtension(entryPoint, "exe")));

            var started = await RunManagedCliAsync("start");
            Assert.True(started.ExitCode == 0, started.Stdout + Environment.NewLine + started.Stderr);
            using var startJson = JsonDocument.Parse(started.Stdout);
            Assert.True(startJson.RootElement.GetProperty("success").GetBoolean());

            var status = await RunManagedCliAsync("status");
            Assert.True(status.ExitCode == 0, status.Stdout + Environment.NewLine + status.Stderr);
            using var statusJson = JsonDocument.Parse(status.Stdout);
            var data = statusJson.RootElement.GetProperty("data");
            Assert.True(data.GetProperty("running").GetBoolean());
            Assert.True(DaemonProcessTracker.TryGetTrackedProcess(_testPipeName, out var daemon));
            using (daemon)
            {
                Assert.Equal(data.GetProperty("processId").GetInt32(), daemon.Id);
                Assert.Equal(dotnet, daemon.MainModule?.FileName, ignoreCase: true);
            }
        });
        var cleanup = await Record.ExceptionAsync(async () =>
        {
            DaemonProcessTracker.TryGetTrackedProcess(_testPipeName, out var daemon);
            using (daemon)
            {
                if (daemon is not null)
                {
                    _ = daemon.Handle;
                    var stopped = await RunManagedCliAsync("stop");
                    Assert.True(stopped.ExitCode == 0, stopped.Stdout + Environment.NewLine + stopped.Stderr);
                    await daemon.WaitForExitAsync().WaitAsync(TimeSpan.FromSeconds(5));
                }
            }
            Assert.False(DaemonAutoStart.IsDaemonMutexHeld(_testPipeName));
            directory.Delete(recursive: true);
        });
        if (failure is not null && cleanup is not null)
            throw new AggregateException(failure, cleanup);
        if (failure is not null || cleanup is not null)
            ExceptionDispatchInfo.Capture((failure ?? cleanup)!).Throw();
    }

    [Fact]
    public async Task ServiceStart_WhenDaemonMutexHeldButUnresponsive_ReturnsActionableError()
    {
        await using var heldMutex = await HeldMutex.AcquireAsync(DaemonAutoStart.GetDaemonMutexName(_testPipeName));

        var result = await CliProcessHelper.RunAsync("service start", timeoutMs: 20000, environmentVariables: TestEnv);
        _output.WriteLine($"Start response: {result.Stdout}");
        _output.WriteLine($"Start stderr: {result.Stderr}");

        using var json = JsonDocument.Parse(result.Stdout);
        Assert.Equal(1, result.ExitCode);
        Assert.False(json.RootElement.GetProperty("success").GetBoolean());

        var error = json.RootElement.GetProperty("error").GetProperty("message").GetString();
        Assert.NotNull(error);
        Assert.Contains("not responding", error, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("workbooks remain owned", error, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("service stop", error, StringComparison.OrdinalIgnoreCase);
        Assert.False(json.RootElement.TryGetProperty("errorMessage", out _));
    }

    [Fact]
    public async Task ServiceStart_WhenDaemonAcceptsConnectionButNeverReplies_ReturnsActionableError()
    {
        await using var heldMutex = await HeldMutex.AcquireAsync(DaemonAutoStart.GetDaemonMutexName(_testPipeName));

        await using var stalledDaemon = new StalledPipeServer(_testPipeName, _output);
        await stalledDaemon.StartAsync();

        var result = await CliProcessHelper.RunAsync("service start", timeoutMs: 20000, environmentVariables: TestEnv);
        _output.WriteLine($"Start response: {result.Stdout}");
        _output.WriteLine($"Start stderr: {result.Stderr}");

        using var json = JsonDocument.Parse(result.Stdout);
        Assert.Equal(1, result.ExitCode);
        Assert.False(json.RootElement.GetProperty("success").GetBoolean());

        var error = json.RootElement.GetProperty("error").GetProperty("message").GetString();
        Assert.NotNull(error);
        Assert.Contains("not responding", error, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("workbooks remain owned", error, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("service stop", error, StringComparison.OrdinalIgnoreCase);
    }

}

[Trait("Layer", "CLI")]
[Trait("Category", "Integration")]
[Trait("Feature", "ServiceDaemon")]
[Trait("RequiresExcel", "false")]
[Trait("AdapterTestKind", "System")]
[Trait("Speed", "Medium")]
public sealed class CliDaemonStartupTests(ITestOutputHelper output) : CliDaemonTestBase(output)
{
    [Fact]
    public async Task ServiceStart_WhenDaemonStartupExceedsBusyTimeout_WaitsForStartupReadiness()
    {
        var result = await RunWithDelayedStartingDaemonAsync(TimeSpan.FromSeconds(18));
        _output.WriteLine($"Slow startup response: {result.Stdout}");
        _output.WriteLine($"Slow startup stderr: {result.Stderr}");

        using var json = JsonDocument.Parse(result.Stdout);
        Assert.Equal(0, result.ExitCode);
        Assert.True(json.RootElement.GetProperty("success").GetBoolean());
    }

    [Fact]
    public async Task ServiceStart_WhenStartupMarkerAppearsDuringBusyWait_UsesOriginalStartupDeadline()
    {
        var stopwatch = Stopwatch.StartNew();
        var result = await RunWithLateStartingMarkerAsync(
            markerDelay: TimeSpan.FromSeconds(8),
            startupDelay: TimeSpan.FromSeconds(33));
        stopwatch.Stop();
        _output.WriteLine($"Late startup marker response: {result.Stdout}");
        _output.WriteLine($"Late startup marker stderr: {result.Stderr}");
        _output.WriteLine($"Late startup marker elapsed: {stopwatch.Elapsed}");

        using var json = JsonDocument.Parse(result.Stdout);
        Assert.Equal(1, result.ExitCode);
        Assert.False(json.RootElement.GetProperty("success").GetBoolean());
        Assert.Contains("ready", json.RootElement.GetProperty("error").GetProperty("message").GetString(), StringComparison.OrdinalIgnoreCase);
        Assert.InRange(stopwatch.Elapsed, TimeSpan.FromSeconds(29), TimeSpan.FromSeconds(37));
    }

    [Fact]
    public async Task ServiceStart_WhenOnlyLifecycleLockIsHeld_UsesSingleStartupDeadline()
    {
        await using var startupLock = await HeldMutex.AcquireAsync(
            DaemonAutoStart.GetDaemonStartupLockName(_testPipeName));

        var stopwatch = Stopwatch.StartNew();
        var result = await CliProcessHelper.RunAsync(
            "service start",
            timeoutMs: 50000,
            environmentVariables: TestEnv);
        stopwatch.Stop();

        _output.WriteLine($"Contended startup response: {result.Stdout}");
        _output.WriteLine($"Contended startup stderr: {result.Stderr}");
        _output.WriteLine($"Contended startup elapsed: {stopwatch.Elapsed}");

        using var json = JsonDocument.Parse(result.Stdout);
        Assert.Equal(1, result.ExitCode);
        Assert.False(json.RootElement.GetProperty("success").GetBoolean());
        Assert.Contains("ready", json.RootElement.GetProperty("error").GetProperty("message").GetString(), StringComparison.OrdinalIgnoreCase);
        Assert.InRange(stopwatch.Elapsed, TimeSpan.FromSeconds(29), TimeSpan.FromSeconds(36));
        Assert.False(DaemonAutoStart.IsDaemonMutexHeld(_testPipeName));
        Assert.False(DaemonAutoStart.IsDaemonStartupInProgress(_testPipeName));
    }

}

[Trait("Layer", "CLI")]
[Trait("Category", "Integration")]
[Trait("Feature", "ServiceDaemon")]
[Trait("RequiresExcel", "false")]
[Trait("AdapterTestKind", "System")]
[Trait("Speed", "Medium")]
public sealed class CliDaemonStartTests(ITestOutputHelper output) : CliDaemonTestBase(output)
{
    [Fact]
    public async Task ServiceStart_WhenDaemonMutexExistsButIsNotOwned_StartsDaemon()
    {
        var mutexName = DaemonAutoStart.GetDaemonMutexName(_testPipeName);
        using var staleMutex = new Mutex(initiallyOwned: false, mutexName, out var createdNew);
        Assert.True(createdNew, "Test pipe should not have a pre-existing daemon mutex");

        var result = await CliProcessHelper.RunAsync("service start", timeoutMs: 15000, environmentVariables: TestEnv);
        _output.WriteLine($"Start response: {result.Stdout}");
        _output.WriteLine($"Start stderr: {result.Stderr}");

        using var startJson = JsonDocument.Parse(result.Stdout);
        Assert.Equal(0, result.ExitCode);
        Assert.True(startJson.RootElement.GetProperty("success").GetBoolean());

        var (statusResult, statusJson) = await CliProcessHelper.RunJsonAsync("service status", environmentVariables: TestEnv);
        Assert.Equal(0, statusResult.ExitCode);
        Assert.True(statusJson.RootElement.GetProperty("data").GetProperty("running").GetBoolean());

        var processId = statusJson.RootElement.GetProperty("data").GetProperty("processId").GetInt32();
        _daemonProcess = Process.GetProcessById(processId);
    }

    [Fact]
    public async Task ServiceStart_WhenStartupMutexIsAbandoned_StartsDaemon()
    {
        using var abandonedStartupMutex = CreateAbandonedMutex(DaemonAutoStart.GetDaemonStartupLockName(_testPipeName));

        var result = await CliProcessHelper.RunAsync("service start", timeoutMs: 15000, environmentVariables: TestEnv);
        _output.WriteLine($"Start response: {result.Stdout}");
        _output.WriteLine($"Start stderr: {result.Stderr}");

        using var startJson = JsonDocument.Parse(result.Stdout);
        Assert.Equal(0, result.ExitCode);
        Assert.True(startJson.RootElement.GetProperty("success").GetBoolean());

        var (statusResult, statusJson) = await CliProcessHelper.RunJsonAsync("service status", environmentVariables: TestEnv);
        Assert.Equal(0, statusResult.ExitCode);
        Assert.True(statusJson.RootElement.GetProperty("data").GetProperty("running").GetBoolean());

        var processId = statusJson.RootElement.GetProperty("data").GetProperty("processId").GetInt32();
        _daemonProcess = Process.GetProcessById(processId);
    }

    [Fact]
    public async Task ServiceStart_ConcurrentStartRequests_LeaveSingleResponsiveDaemon()
    {
        var startTasks = Enumerable.Range(0, 5)
            .Select(_ => CliProcessHelper.RunAsync("service start", timeoutMs: 20000, environmentVariables: TestEnv))
            .ToArray();

        var results = await Task.WhenAll(startTasks);
        foreach (var result in results)
        {
            _output.WriteLine($"Concurrent start response: {result.Stdout}");
            _output.WriteLine($"Concurrent start stderr: {result.Stderr}");
            Assert.Equal(0, result.ExitCode);
            using var json = JsonDocument.Parse(result.Stdout);
            Assert.True(json.RootElement.GetProperty("success").GetBoolean());
        }

        var (statusResult, statusJson) = await CliProcessHelper.RunJsonAsync("service status", environmentVariables: TestEnv);
        Assert.Equal(0, statusResult.ExitCode);
        Assert.True(statusJson.RootElement.GetProperty("data").GetProperty("running").GetBoolean());

        var processId = statusJson.RootElement.GetProperty("data").GetProperty("processId").GetInt32();
        _daemonProcess = Process.GetProcessById(processId);
    }

}

[Trait("Layer", "CLI")]
[Trait("Category", "Integration")]
[Trait("Feature", "ServiceDaemon")]
[Trait("RequiresExcel", "false")]
[Trait("AdapterTestKind", "System")]
[Trait("Speed", "Medium")]
public sealed class CliDaemonObservationTests(ITestOutputHelper output) : CliDaemonTestBase(output)
{
    [Fact]
    public async Task SessionList_LostReplyWithoutMutex_ReportsUnknownInsteadOfEmptySuccess()
    {
        Task<CliResult> command;
        using (var server = ServiceSecurity.CreateSecureServer(ServiceClient.GetControlPipeName(_testPipeName)))
        {
            Assert.True(DaemonConnectionPolicy.Observe(_testPipeName).IsStopped);
            using var cancellation = new CancellationTokenSource(TimeSpan.FromSeconds(15));
            var accepted = server.WaitForConnectionAsync(cancellation.Token);
            command = CliProcessHelper.RunAsync("session list", timeoutMs: 15000, environmentVariables: TestEnv);
            await RequireControlConnectionAsync(accepted, command);
            // Close the entire endpoint after the request starts. A disconnected
            // server handle alone still advertises a pipe that could accept more work.
            Assert.Equal(1, await server.ReadAsync(new byte[1], cancellation.Token));
        }

        var result = await command;
        Assert.Equal(1, result.ExitCode);
        using var json = JsonDocument.Parse(result.Stdout);
        var root = json.RootElement;
        Assert.False(root.GetProperty("success").GetBoolean());
        Assert.Equal("ServiceUnavailable", root.GetProperty("error").GetProperty("category").GetString());
        Assert.Equal("unknown", root.GetProperty("partialState").GetProperty("outcome").GetString());
        var data = root.GetProperty("data");
        Assert.Equal("stopped", data.GetProperty("daemonState").GetString());
        Assert.False(data.GetProperty("running").GetBoolean());
        Assert.False(data.TryGetProperty("count", out _));
        Assert.False(data.TryGetProperty("sessions", out _));
    }

    private static async Task RequireControlConnectionAsync(Task connected, Task<CliResult> command)
    {
        await Task.WhenAny(connected, command);
        if (!connected.IsCompletedSuccessfully)
        {
            var result = await command;
            Assert.Fail($"No control connection. CLI exited with {result.ExitCode}. " +
                $"stdout={result.Stdout} stderr={result.Stderr}");
        }
    }

    private async Task OccupyControlPipeWithoutMutexAsync(
        NamedPipeServerStream busy, NamedPipeClientStream blocker, CancellationToken token)
    {
        await Task.WhenAll(busy.WaitForConnectionAsync(token), blocker.ConnectAsync(token));
        Assert.True(DaemonConnectionPolicy.Observe(_testPipeName).IsStopped);
    }

    [Theory]
    [InlineData("session.list")]
    [InlineData("service.status")]
    public async Task Observation_OccupiedControlPipeWithoutMutex_WaitsForTheNextListener(string command)
    {
        var name = ServiceClient.GetControlPipeName(_testPipeName);
        using var busy = ServiceSecurity.CreateSecureServer(name);
        using var blocker = ServiceSecurity.CreateClient(name);
        using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        await OccupyControlPipeWithoutMutexAsync(busy, blocker, deadline.Token);

        var request = DaemonConnectionPolicy.SendObservedControlRequestAsync(
            _testPipeName, new ServiceRequest { Command = command }, deadline.Token);

        // A live controller can lack a startup marker and still be serving a
        // previous caller beyond the fast probe for an absent service.
        await Task.Delay(DaemonConnectionPolicy.StoppedConnectTimeout + TimeSpan.FromMilliseconds(250), deadline.Token);
        using var listener = ServiceSecurity.CreateSecureServer(name);
        var accepted = listener.WaitForConnectionAsync(deadline.Token);
        await Task.WhenAny(accepted, request);
        if (!accepted.IsCompletedSuccessfully)
            Assert.Fail($"No connection to the next listener. {(await request).ErrorMessage}");

        var target = new DelayedObservationRpcTarget(Task.CompletedTask);
        using var rpc = JsonRpc.Attach(listener, target);
        var response = await request;
        Assert.True(response.Success, response.ErrorMessage);
        Assert.Equal(command, target.Command);
    }

    [Fact]
    public async Task Observation_OccupiedControlPipeWithoutMutex_ReportsUnresponsiveAfterTimeout()
    {
        var name = ServiceClient.GetControlPipeName(_testPipeName);
        using var busy = ServiceSecurity.CreateSecureServer(name);
        using var blocker = ServiceSecurity.CreateClient(name);
        using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        await OccupyControlPipeWithoutMutexAsync(busy, blocker, deadline.Token);

        var failure = await DaemonConnectionPolicy.SendObservedControlRequestAsync(
            _testPipeName, new ServiceRequest { Command = "session.list" }, deadline.Token, TimeSpan.FromMilliseconds(500));
        Assert.Equal("Timeout", failure.ErrorCategory);
        Assert.Null(failure.PartialState);
        var state = DaemonConnectionPolicy.ResolveFailureState(_testPipeName, failure);
        Assert.Equal(DaemonConnectionPolicy.UnresponsiveState, state.Name);
        Assert.True(state.Running);
    }

    [Theory]
    [InlineData("service status")]
    [InlineData("session list")]
    public async Task Observation_AcceptedRequestTimesOutWithoutMutex_ReportsUnknown(string command)
    {
        using var server = ServiceSecurity.CreateSecureServer(ServiceClient.GetControlPipeName(_testPipeName));
        Assert.True(DaemonConnectionPolicy.Observe(_testPipeName).IsStopped);
        using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(20));
        var connected = server.WaitForConnectionAsync(deadline.Token);
        var commandTask = CliProcessHelper.RunAsync(command, timeoutMs: 20000, environmentVariables: TestEnv);
        await RequireControlConnectionAsync(connected, commandTask);

        // Keep the accepted call and pipe alive through the real client deadline.
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var target = new DelayedObservationRpcTarget(release.Task);
        using var rpc = JsonRpc.Attach(server, target);
        try
        {
            var result = await commandTask;
            Assert.Equal(command.Replace(' ', '.'), target.Command);
            Assert.Equal(1, result.ExitCode);
            using var json = JsonDocument.Parse(result.Stdout);
            var root = json.RootElement;
            Assert.False(root.GetProperty("success").GetBoolean());
            Assert.Equal("Timeout", root.GetProperty("error").GetProperty("category").GetString());
            Assert.Equal("unknown", root.GetProperty("partialState").GetProperty("outcome").GetString());
            if (root.TryGetProperty("data", out var data))
            {
                Assert.False(data.TryGetProperty("sessions", out _));
                Assert.False(data.TryGetProperty("count", out _));
                Assert.False(data.TryGetProperty("processId", out _));
            }
        }
        finally
        {
            release.TrySetResult();
        }
    }

    [Theory]
    [InlineData("service status")]
    [InlineData("session list")]
    public async Task Observation_ResponsiveServiceWithoutMutex_RetainsResponseDeadline(string command)
    {
        using var server = ServiceSecurity.CreateSecureServer(ServiceClient.GetControlPipeName(_testPipeName));
        Assert.True(DaemonConnectionPolicy.Observe(_testPipeName).IsStopped);
        var commandTask = CliProcessHelper.RunAsync(
            command,
            timeoutMs: 15000,
            environmentVariables: TestEnv);
        using var cancellation = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        await RequireControlConnectionAsync(server.WaitForConnectionAsync(cancellation.Token), commandTask);
        var target = new DelayedObservationRpcTarget();
        using var rpc = JsonRpc.Attach(server, target);
        var result = await commandTask;

        using var json = JsonDocument.Parse(result.Stdout);
        Assert.Equal(0, result.ExitCode);
        Assert.True(json.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("running", json.RootElement.GetProperty("data").GetProperty("daemonState").GetString());
        Assert.Equal(command.Replace(' ', '.'), target.Command);
        if (command == "service status")
        {
            Assert.True(json.RootElement.GetProperty("data").GetProperty("running").GetBoolean());
            Assert.Equal(42, json.RootElement.GetProperty("data").GetProperty("processId").GetInt32());
            Assert.Equal(1, json.RootElement.GetProperty("data").GetProperty("sessionCount").GetInt32());
        }
        else
        {
            Assert.Equal(1, json.RootElement.GetProperty("data").GetProperty("count").GetInt32());
            var session = Assert.Single(json.RootElement.GetProperty("data").GetProperty("sessions").EnumerateArray());
            Assert.Equal("test-session", session.GetProperty("sessionId").GetString());
        }
    }

    [Theory]
    [InlineData("service.status")]
    [InlineData("session.list")]
    public async Task Observation_StartupMarkerAppearsDuringStoppedProbe_WaitsForService(string command)
    {
        Assert.True(DaemonConnectionPolicy.Observe(_testPipeName).IsStopped);
        var requestTask = DaemonConnectionPolicy.SendObservedControlRequestAsync(
            _testPipeName,
            new ServiceRequest { Command = command },
            CancellationToken.None);
        await using var marker = await HeldMutex.AcquireAsync(
            GetDaemonStartingMarkerName(_testPipeName));
        using var service = CreateController();
        Task? serviceTask = null;
        try
        {
            await Task.Delay(TimeSpan.FromMilliseconds(300));
            Assert.False(requestTask.IsCompleted, "Newly observed startup must retain the control deadline.");
            serviceTask = Task.Run(() => service.RunAsync(_testPipeName));
            var response = await requestTask.WaitAsync(TimeSpan.FromSeconds(5));

            Assert.True(response.Success, response.ErrorMessage);
            Assert.Null(response.ErrorMessage);
            Assert.NotNull(response.Result);
            using var json = JsonDocument.Parse(response.Result);
            if (command == "service.status")
            {
                Assert.True(json.RootElement.GetProperty("running").GetBoolean());
                Assert.Equal(Environment.ProcessId, json.RootElement.GetProperty("processId").GetInt32());
            }
            else
            {
                Assert.Equal(0, json.RootElement.GetProperty("count").GetInt32());
                Assert.Empty(json.RootElement.GetProperty("sessions").EnumerateArray());
            }
        }
        finally
        {
            await service.RequestShutdownAsync();
            if (serviceTask != null)
            {
                await serviceTask.WaitAsync(TimeSpan.FromSeconds(5));
            }
            await requestTask.WaitAsync(TimeSpan.FromSeconds(12));
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Observation_StoppedProbe_PreservesCallerCancellation(bool alreadyCancelled)
    {
        using var cancellation = new CancellationTokenSource();
        if (alreadyCancelled)
        {
            cancellation.Cancel();
        }

        var requestTask = DaemonConnectionPolicy.SendObservedControlRequestAsync(
            _testPipeName,
            new ServiceRequest { Command = "service.status" },
            cancellation.Token);
        cancellation.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => requestTask);
    }

    private sealed class DelayedObservationRpcTarget(Task? responseGate = null)
    {
        internal string? Command { get; private set; }

        public async Task<ServiceResponse> ProcessCommandAsync(ServiceRequest request)
        {
            Command = request.Command;
            await (responseGate ?? Task.Delay(TimeSpan.FromMilliseconds(300)));
            return new ServiceResponse
            {
                Success = true,
                Command = request.Command,
                Result = request.Command == "service.status"
                    ? ServiceProtocol.Serialize(new ServiceStatus
                    {
                        Running = true,
                        ProcessId = 42,
                        SessionCount = 1,
                        StartTime = DateTime.UtcNow - TimeSpan.FromSeconds(5)
                    })
                    : """{"success":true,"sessions":[{"sessionId":"test-session"}],"count":1}"""
            };
        }
    }

    [Fact]
    public async Task ServiceStatus_WhenDaemonIsNotRunning_ReportsStoppedState()
    {
        var environment = TestEnv;
        environment["EXCELMCP_TELEMETRY_MODE"] = "off";
        var stopwatch = Stopwatch.StartNew();
        var result = await CliProcessHelper.RunAsync("service status", timeoutMs: 10000, environmentVariables: environment);
        stopwatch.Stop();
        _output.WriteLine($"Status response: {result.Stdout}");
        _output.WriteLine($"Status stderr: {result.Stderr}");

        using var json = JsonDocument.Parse(result.Stdout);
        Assert.Equal(0, result.ExitCode);
        Assert.True(json.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("stopped", json.RootElement.GetProperty("data").GetProperty("daemonState").GetString());
        Assert.False(json.RootElement.GetProperty("data").GetProperty("running").GetBoolean());
        Assert.Equal(0, json.RootElement.GetProperty("data").GetProperty("processId").GetInt32());
        Assert.Equal(0, json.RootElement.GetProperty("data").GetProperty("sessionCount").GetInt32());
        Assert.False(json.RootElement.GetProperty("data").TryGetProperty("startTime", out _));
        Assert.Equal("0.00:00:00", json.RootElement.GetProperty("data").GetProperty("uptime").GetString());
        Assert.False(json.RootElement.TryGetProperty("error", out _));
        Assert.InRange(stopwatch.Elapsed, TimeSpan.Zero, TimeSpan.FromSeconds(1.5));
    }

    [Fact]
    public async Task SessionList_WhenDaemonIsNotRunning_ReturnsConfirmedEmptyList()
    {
        var environment = TestEnv;
        environment["EXCELMCP_TELEMETRY_MODE"] = "off";
        var stopwatch = Stopwatch.StartNew();
        var result = await CliProcessHelper.RunAsync("session list", timeoutMs: 10000, environmentVariables: environment);
        stopwatch.Stop();
        _output.WriteLine($"Session list response: {result.Stdout}");
        _output.WriteLine($"Session list stderr: {result.Stderr}");

        using var json = JsonDocument.Parse(result.Stdout);
        Assert.Equal(0, result.ExitCode);
        Assert.True(json.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("stopped", json.RootElement.GetProperty("data").GetProperty("daemonState").GetString());
        Assert.Equal(0, json.RootElement.GetProperty("data").GetProperty("count").GetInt32());
        Assert.Empty(json.RootElement.GetProperty("data").GetProperty("sessions").EnumerateArray());
        Assert.False(json.RootElement.TryGetProperty("error", out _));
        Assert.InRange(stopwatch.Elapsed, TimeSpan.Zero, TimeSpan.FromSeconds(1.5));
    }

    [Fact]
    public async Task ServiceStatus_WhenStartupIsInProgressButNotReady_ReportsStartingState()
    {
        await using var daemonMutex = await HeldMutex.AcquireAsync(
            DaemonAutoStart.GetDaemonMutexName(_testPipeName));
        await using var startingMarker = await HeldMutex.AcquireAsync(
            GetDaemonStartingMarkerName(_testPipeName));

        var result = await CliProcessHelper.RunAsync("service status", timeoutMs: 20000, environmentVariables: TestEnv);
        _output.WriteLine($"Starting status response: {result.Stdout}");
        _output.WriteLine($"Starting status stderr: {result.Stderr}");

        using var json = JsonDocument.Parse(result.Stdout);
        Assert.Equal(1, result.ExitCode);
        Assert.False(json.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("starting", json.RootElement.GetProperty("data").GetProperty("daemonState").GetString());
        Assert.False(json.RootElement.GetProperty("data").GetProperty("running").GetBoolean());
        Assert.False(json.RootElement.GetProperty("data").TryGetProperty("processId", out _));
        Assert.Contains("timed out", json.RootElement.GetProperty("error").GetProperty("message").GetString(), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task SessionList_WhenStartupIsInProgressButNotReady_FailsWithoutEmptySessions()
    {
        await using var daemonMutex = await HeldMutex.AcquireAsync(
            DaemonAutoStart.GetDaemonMutexName(_testPipeName));
        await using var startingMarker = await HeldMutex.AcquireAsync(
            GetDaemonStartingMarkerName(_testPipeName));

        var result = await CliProcessHelper.RunAsync("session list", timeoutMs: 20000, environmentVariables: TestEnv);
        _output.WriteLine($"Starting session list response: {result.Stdout}");
        _output.WriteLine($"Starting session list stderr: {result.Stderr}");

        using var json = JsonDocument.Parse(result.Stdout);
        Assert.Equal(1, result.ExitCode);
        Assert.False(json.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("starting", json.RootElement.GetProperty("data").GetProperty("daemonState").GetString());
        Assert.False(json.RootElement.GetProperty("data").GetProperty("running").GetBoolean());
        Assert.False(json.RootElement.GetProperty("data").TryGetProperty("sessions", out _));
        Assert.Contains("timed out", json.RootElement.GetProperty("error").GetProperty("message").GetString(), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task ServiceStatus_WhenDaemonBecomesReadyAfterLegacyTimeout_WaitsAndSucceeds()
    {
        var result = await RunWithDelayedServiceAsync("service status", TimeSpan.FromSeconds(3));
        _output.WriteLine($"Delayed status response: {result.Stdout}");
        _output.WriteLine($"Delayed status stderr: {result.Stderr}");

        using var json = JsonDocument.Parse(result.Stdout);
        Assert.Equal(0, result.ExitCode);
        Assert.True(json.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("running", json.RootElement.GetProperty("data").GetProperty("daemonState").GetString());
        Assert.True(json.RootElement.GetProperty("data").GetProperty("running").GetBoolean());
    }

    [Fact]
    public async Task SessionList_WhenDaemonBecomesReadyAfterLegacyTimeout_ReturnsGenuineEmptyList()
    {
        var result = await RunWithDelayedServiceAsync("session list", TimeSpan.FromSeconds(3));
        _output.WriteLine($"Delayed session list response: {result.Stdout}");
        _output.WriteLine($"Delayed session list stderr: {result.Stderr}");

        using var json = JsonDocument.Parse(result.Stdout);
        Assert.Equal(0, result.ExitCode);
        Assert.True(json.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("running", json.RootElement.GetProperty("data").GetProperty("daemonState").GetString());
        Assert.Equal(0, json.RootElement.GetProperty("data").GetProperty("count").GetInt32());
        Assert.Empty(json.RootElement.GetProperty("data").GetProperty("sessions").EnumerateArray());
        Assert.False(json.RootElement.TryGetProperty("error", out _));
    }

    [Fact]
    public async Task ServiceStatus_WhenDaemonAcceptsConnectionButNeverReplies_ReportsUnresponsiveState()
    {
        await using var heldMutex = await HeldMutex.AcquireAsync(DaemonAutoStart.GetDaemonMutexName(_testPipeName));
        await using var stalledDaemon = new StalledPipeServer(_testPipeName, _output);
        await stalledDaemon.StartAsync();

        var result = await CliProcessHelper.RunAsync("service status", timeoutMs: 20000, environmentVariables: TestEnv);
        _output.WriteLine($"Status response: {result.Stdout}");
        _output.WriteLine($"Status stderr: {result.Stderr}");

        using var json = JsonDocument.Parse(result.Stdout);
        Assert.Equal(1, result.ExitCode);
        Assert.False(json.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("unresponsive", json.RootElement.GetProperty("data").GetProperty("daemonState").GetString());
        Assert.True(json.RootElement.GetProperty("data").GetProperty("running").GetBoolean());

        var error = json.RootElement.GetProperty("error").GetProperty("message").GetString();
        Assert.NotNull(error);
        Assert.Contains("timed out", error, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task ServiceStatus_WhenConnectConsumesPartOfDeadline_UsesOneControlTimeout()
    {
        await using var heldMutex = await HeldMutex.AcquireAsync(DaemonAutoStart.GetDaemonMutexName(_testPipeName));
        await using var stalledDaemon = new StalledPipeServer(
            _testPipeName,
            _output,
            TimeSpan.FromSeconds(6));

        var stopwatch = Stopwatch.StartNew();
        var commandTask = CliProcessHelper.RunAsync(
            "service status",
            timeoutMs: 20000,
            environmentVariables: TestEnv);
        await stalledDaemon.StartAsync();
        var result = await commandTask;
        stopwatch.Stop();

        _output.WriteLine($"Deadline status response: {result.Stdout}");
        _output.WriteLine($"Deadline status stderr: {result.Stderr}");
        _output.WriteLine($"Deadline status elapsed: {stopwatch.Elapsed}");

        using var json = JsonDocument.Parse(result.Stdout);
        Assert.Equal(1, result.ExitCode);
        Assert.False(json.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("unresponsive", json.RootElement.GetProperty("data").GetProperty("daemonState").GetString());
        Assert.True(json.RootElement.GetProperty("data").GetProperty("running").GetBoolean());
        Assert.Contains("timed out", json.RootElement.GetProperty("error").GetProperty("message").GetString(), StringComparison.OrdinalIgnoreCase);
        Assert.InRange(stopwatch.Elapsed, TimeSpan.Zero, TimeSpan.FromSeconds(14));
    }

    [Fact]
    public async Task SessionList_WhenDaemonAcceptsConnectionButNeverReplies_FailsQuicklyWithTimeoutError()
    {
        await using var heldMutex = await HeldMutex.AcquireAsync(DaemonAutoStart.GetDaemonMutexName(_testPipeName));
        await using var stalledDaemon = new StalledPipeServer(_testPipeName, _output);
        await stalledDaemon.StartAsync();

        var result = await CliProcessHelper.RunAsync("session list", timeoutMs: 20000, environmentVariables: TestEnv);
        _output.WriteLine($"Session list response: {result.Stdout}");
        _output.WriteLine($"Session list stderr: {result.Stderr}");

        using var json = JsonDocument.Parse(result.Stdout);
        Assert.Equal(1, result.ExitCode);
        Assert.False(json.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("unresponsive", json.RootElement.GetProperty("data").GetProperty("daemonState").GetString());
        Assert.True(json.RootElement.GetProperty("data").GetProperty("running").GetBoolean());
        Assert.False(json.RootElement.GetProperty("data").TryGetProperty("sessions", out _));

        var error = json.RootElement.GetProperty("error").GetProperty("message").GetString();
        Assert.NotNull(error);
        Assert.Contains("timed out", error, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task SessionList_WhenMutexDisappearsButControlPipeRemains_DoesNotInventEmptyInventory()
    {
        HeldMutex? heldMutex = await HeldMutex.AcquireAsync(DaemonAutoStart.GetDaemonMutexName(_testPipeName));
        await using var stalledDaemon = new StalledPipeServer(_testPipeName, _output);
        try
        {
            await stalledDaemon.StartAsync();
            var commandTask = CliProcessHelper.RunAsync(
                "session list",
                timeoutMs: 20000,
                environmentVariables: TestEnv);
            await stalledDaemon.WaitForConnectionAsync();
            await heldMutex.DisposeAsync();
            heldMutex = null;
            Assert.False(DaemonAutoStart.IsDaemonMutexHeld(_testPipeName));
            Assert.True(DaemonAutoStart.ControlPipeExists(_testPipeName));

            var result = await commandTask;
            _output.WriteLine($"Stalled endpoint response: {result.Stdout}");
            _output.WriteLine($"Stalled endpoint stderr: {result.Stderr}");

            using var json = JsonDocument.Parse(result.Stdout);
            Assert.Equal(1, result.ExitCode);
            var root = json.RootElement;
            Assert.False(root.GetProperty("success").GetBoolean());
            Assert.Equal("Timeout", root.GetProperty("error").GetProperty("category").GetString());
            Assert.Equal("unknown", root.GetProperty("partialState").GetProperty("outcome").GetString());
            var data = root.GetProperty("data");
            Assert.Equal("unresponsive", data.GetProperty("daemonState").GetString());
            Assert.True(data.GetProperty("running").GetBoolean());
            Assert.False(data.TryGetProperty("count", out _));
            Assert.False(data.TryGetProperty("sessions", out _));
        }
        finally
        {
            if (heldMutex != null)
            {
                await heldMutex.DisposeAsync();
            }
        }
    }

}

[Trait("Layer", "CLI")]
[Trait("Category", "Integration")]
[Trait("Feature", "ServiceDaemon")]
[Trait("RequiresExcel", "false")]
[Trait("AdapterTestKind", "System")]
[Trait("Speed", "Medium")]
public sealed class CliDaemonLifecycleTests(ITestOutputHelper output) : CliDaemonTestBase(output)
{
    [Fact]
    public async Task ServiceRun_StartsAndAcceptsConnections()
    {
        // Start daemon as background process
        _daemonProcess = StartDaemon();
        _output.WriteLine($"Daemon started with PID {_daemonProcess.Id}, pipe: {_testPipeName}");

        // Wait for daemon pipe to be ready
        await WaitForDaemonReadyAsync();

        // Verify we can connect and get status
        var (result, json) = await CliProcessHelper.RunJsonAsync("service status", environmentVariables: TestEnv);
        _output.WriteLine($"Status response: {result.Stdout}");

        Assert.Equal(0, result.ExitCode);
        Assert.True(json.RootElement.GetProperty("success").GetBoolean());
        Assert.True(json.RootElement.GetProperty("data").GetProperty("running").GetBoolean());
        Assert.True(json.RootElement.GetProperty("data").GetProperty("processId").GetInt32() > 0);
    }

    [Fact]
    public async Task ServiceRun_ReportsZeroSessionsInitially()
    {
        _daemonProcess = StartDaemon();
        await WaitForDaemonReadyAsync();

        var (result, json) = await CliProcessHelper.RunJsonAsync("service status", environmentVariables: TestEnv);
        _output.WriteLine($"Status response: {result.Stdout}");

        Assert.Equal(0, result.ExitCode);
        Assert.Equal(0, json.RootElement.GetProperty("data").GetProperty("sessionCount").GetInt32());
    }

    [Fact]
    public async Task SessionList_WhenDaemonIsReadyAndEmpty_ReturnsEmptySuccess()
    {
        _daemonProcess = StartDaemon();
        await WaitForDaemonReadyAsync();

        var (result, json) = await CliProcessHelper.RunJsonAsync("session list", environmentVariables: TestEnv);
        _output.WriteLine($"Session list response: {result.Stdout}");

        Assert.Equal(0, result.ExitCode);
        Assert.True(json.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("running", json.RootElement.GetProperty("data").GetProperty("daemonState").GetString());
        Assert.Equal(0, json.RootElement.GetProperty("data").GetProperty("count").GetInt32());
        Assert.Empty(json.RootElement.GetProperty("data").GetProperty("sessions").EnumerateArray());
        Assert.False(json.RootElement.TryGetProperty("error", out _));
        var controllerId = json.RootElement.GetProperty("data").GetProperty("controllerId").GetGuid();
        Assert.NotEqual(Guid.Empty, controllerId);
        var (nextResult, next) = await CliProcessHelper.RunJsonAsync("session list", environmentVariables: TestEnv);
        Assert.Equal(0, nextResult.ExitCode);
        Assert.Equal(controllerId, next.RootElement.GetProperty("data").GetProperty("controllerId").GetGuid());
    }

    [Fact]
    public async Task ServiceRun_AcceptsDiagPing()
    {
        _daemonProcess = StartDaemon();
        await WaitForDaemonReadyAsync();

        var (result, json) = await CliProcessHelper.RunJsonAsync("diag ping", environmentVariables: TestEnv);
        _output.WriteLine($"Ping response: {result.Stdout}");

        Assert.Equal(0, result.ExitCode);
        Assert.True(json.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("pong", json.RootElement.GetProperty("data").GetProperty("message").GetString());
    }

    [Fact]
    public async Task ServiceStop_ShutsDaemonDown()
    {
        _daemonProcess = StartDaemon();
        await WaitForDaemonReadyAsync();

        // Send stop command
        var stopResult = await CliProcessHelper.RunAsync("service stop", environmentVariables: TestEnv);
        _output.WriteLine($"Stop response: {stopResult.Stdout}");
        Assert.Equal(0, stopResult.ExitCode);

        // Wait for daemon process to exit
        var exited = _daemonProcess.WaitForExit(TimeSpan.FromSeconds(10));
        Assert.True(exited, "Daemon process should exit after stop command");
    }

    [Fact]
    public async Task ServiceStop_WhenDaemonIsUnresponsiveButTracked_PreservesTrackedProcess()
    {
        var mutexName = DaemonAutoStart.GetDaemonMutexName(_testPipeName);
        using var sleeper = StartMutexHoldingProcess(mutexName);
        try
        {
            var ready = await sleeper.StandardOutput.ReadLineAsync()
                .WaitAsync(TimeSpan.FromSeconds(30));
            Assert.Equal("ready", ready);

            DaemonProcessTracker.RegisterProcess(
                _testPipeName,
                sleeper.Id,
                sleeper.StartTime.ToUniversalTime().ToFileTimeUtc());

            var result = await CliProcessHelper.RunAsync("service stop", timeoutMs: 15000, environmentVariables: TestEnv);
            _output.WriteLine($"Unconfirmed stop response: {result.Stdout}");
            _output.WriteLine($"Unconfirmed stop stderr: {result.Stderr}");

            using var json = JsonDocument.Parse(result.Stdout);
            Assert.Equal(1, result.ExitCode);
            Assert.False(json.RootElement.GetProperty("success").GetBoolean());
            Assert.Equal("Timeout", json.RootElement.GetProperty("error").GetProperty("category").GetString());
            Assert.False(sleeper.HasExited);
            Assert.True(File.Exists(DaemonProcessTracker.GetTrackingFilePath(_testPipeName)));
        }
        finally
        {
            if (!sleeper.HasExited)
            {
                sleeper.Kill();
                await sleeper.WaitForExitAsync();
            }
            DaemonProcessTracker.Clear(_testPipeName);
        }
    }

    [Fact]
    public async Task ServiceRun_SecondInstance_ExitsImmediatelyWithoutDuplicate()
    {
        // Start first daemon and wait until it is ready
        _daemonProcess = StartDaemon();
        await WaitForDaemonReadyAsync();
        _output.WriteLine($"First daemon running (PID {_daemonProcess.Id})");

        // Start a second daemon with the same pipe name — it should detect the mutex
        // held by the first daemon and exit immediately (exit code 0)
        var secondDaemon = StartDaemon();
        _output.WriteLine($"Second daemon started (PID {secondDaemon.Id})");

        var secondExited = secondDaemon.WaitForExit(TimeSpan.FromSeconds(5));
        _output.WriteLine(secondExited
            ? $"Second daemon exited with code {secondDaemon.ExitCode}"
            : "Second daemon did NOT exit within timeout — duplicate running!");

        try
        {
            Assert.True(secondExited, "Second daemon should exit immediately when a daemon is already running");
            Assert.Equal(0, secondDaemon.ExitCode);
        }
        finally
        {
            if (!secondDaemon.HasExited)
                secondDaemon.Kill(entireProcessTree: true);
            secondDaemon.Dispose();
        }

        // First daemon should still be alive and responsive
        var (statusResult, statusJson) = await CliProcessHelper.RunJsonAsync("service status", environmentVariables: TestEnv);
        Assert.Equal(0, statusResult.ExitCode);
        Assert.True(statusJson.RootElement.GetProperty("data").GetProperty("running").GetBoolean(),
            "First daemon should still be running after second-instance exit");
    }

    [Fact]
    public async Task ServiceRun_MutexReleasedAfterShutdown_NewDaemonCanStart()
    {
        // Start a daemon and shut it down
        var firstDaemon = StartDaemon();
        await WaitForDaemonReadyAsync();
        _output.WriteLine($"First daemon running (PID {firstDaemon.Id})");

        var stopResult = await CliProcessHelper.RunAsync("service stop", environmentVariables: TestEnv);
        Assert.Equal(0, stopResult.ExitCode);

        var firstExited = firstDaemon.WaitForExit(TimeSpan.FromSeconds(10));
        Assert.True(firstExited, "First daemon should exit after stop");
        firstDaemon.Dispose();
        _output.WriteLine("First daemon stopped");

        // A new daemon should now be able to start (mutex was released)
        _daemonProcess = StartDaemon();
        await WaitForDaemonReadyAsync();

        var (statusResult, statusJson) = await CliProcessHelper.RunJsonAsync("service status", environmentVariables: TestEnv);
        _output.WriteLine($"Second daemon status: {statusResult.Stdout}");

        Assert.Equal(0, statusResult.ExitCode);
        Assert.True(statusJson.RootElement.GetProperty("data").GetProperty("running").GetBoolean(),
            "A new daemon should start successfully after the previous one released the mutex");
    }

}

public abstract class CliDaemonTestBase(ITestOutputHelper output) : IAsyncLifetime
{
    private protected readonly ITestOutputHelper _output = output;
    private protected readonly string _testPipeName = $"excelmcp-test-daemon-{Guid.NewGuid():N}";
    private protected Process? _daemonProcess;
    private protected Dictionary<string, string> TestEnv => new() { ["EXCELMCP_CLI_PIPE"] = _testPipeName };

    public Task InitializeAsync() => Task.CompletedTask;

    public Task DisposeAsync()
    {
        KillDaemon();
        return Task.CompletedTask;
    }

    private protected Process StartDaemon()
    {
        var exePath = CliProcessHelper.GetExePath();
        var startInfo = new ProcessStartInfo
        {
            FileName = exePath,
            Arguments = $"service run --pipe-name {_testPipeName}",
            UseShellExecute = false,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            CreateNoWindow = true,
            WorkingDirectory = Path.GetDirectoryName(exePath)!
        };

        var process = new Process { StartInfo = startInfo };
        process.Start();
        return process;
    }

    private protected static Mutex CreateAbandonedMutex(string mutexName)
    {
        Mutex? mutex = null;
        Exception? threadException = null;
        using var acquired = new ManualResetEventSlim(false);
        var thread = new Thread(() =>
        {
            try
            {
                mutex = new Mutex(initiallyOwned: false, mutexName, out _);
                mutex.WaitOne();
                acquired.Set();
            }
            catch (Exception ex)
            {
                threadException = ex;
                acquired.Set();
            }
        })
        {
            IsBackground = true,
            Name = $"AbandonedMutex-{mutexName}"
        };

        thread.Start();
        Assert.True(acquired.Wait(TimeSpan.FromSeconds(5)), $"Test mutex '{mutexName}' was not acquired");
        Assert.True(thread.Join(TimeSpan.FromSeconds(5)), $"Test thread for mutex '{mutexName}' did not exit");
        Assert.Null(threadException);

        return mutex ?? throw new InvalidOperationException($"Test mutex '{mutexName}' was not created.");
    }

    private protected static Process StartMutexHoldingProcess(string mutexName)
    {
        var process = new Process
        {
            StartInfo = new ProcessStartInfo
            {
                FileName = "pwsh",
                Arguments = $"-NoLogo -NoProfile -NonInteractive -Command \"$created = $false; $m = New-Object System.Threading.Mutex($true, '{mutexName}', [ref]$created); if (-not $created) {{ exit 99 }}; try {{ Write-Output 'ready'; Start-Sleep -Seconds 60 }} finally {{ $m.ReleaseMutex(); $m.Dispose() }}\"",
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                CreateNoWindow = true
            }
        };

        process.Start();
        return process;
    }

    private protected async Task WaitForDaemonReadyAsync(int maxRetries = 20, int delayMs = 500)
    {
        for (var i = 0; i < maxRetries; i++)
        {
            try
            {
                var result = await CliProcessHelper.RunAsync("service status", timeoutMs: 5000, environmentVariables: TestEnv);
                if (result.ExitCode == 0 && result.Stdout.Contains("\"running\":true"))
                {
                    _output.WriteLine($"Daemon ready after {(i + 1) * delayMs}ms");
                    return;
                }
            }
            catch (Exception)
            {
                // Daemon not ready yet
            }

            await Task.Delay(delayMs);
        }

        throw new TimeoutException($"CLI daemon did not become ready within {maxRetries * delayMs}ms");
    }

    private protected async Task<CliResult> RunWithDelayedServiceAsync(string command, TimeSpan startupDelay)
    {
        await using var heldMutex = await HeldMutex.AcquireAsync(DaemonAutoStart.GetDaemonMutexName(_testPipeName));
        using var service = CreateController();
        var commandTask = CliProcessHelper.RunAsync(
            command,
            timeoutMs: 15000,
            environmentVariables: TestEnv);

        await Task.Delay(startupDelay);
        var serviceTask = Task.Run(() => service.RunAsync(_testPipeName));
        try
        {
            return await commandTask;
        }
        finally
        {
            await service.RequestShutdownAsync();
            await serviceTask.WaitAsync(TimeSpan.FromSeconds(5));
        }
    }

    private protected async Task<CliResult> RunWithDelayedStartingDaemonAsync(TimeSpan startupDelay)
    {
        await using var daemonMutex = await HeldMutex.AcquireAsync(
            DaemonAutoStart.GetDaemonMutexName(_testPipeName));
        await using var startupLock = await HeldMutex.AcquireAsync(
            DaemonAutoStart.GetDaemonStartupLockName(_testPipeName));
        await using var startingMarker = await HeldMutex.AcquireAsync(
            GetDaemonStartingMarkerName(_testPipeName));
        using var service = CreateController();
        var commandTask = CliProcessHelper.RunAsync(
            "service start",
            timeoutMs: 25000,
            environmentVariables: TestEnv);

        await Task.Delay(startupDelay);
        var serviceTask = Task.Run(() => service.RunAsync(_testPipeName));
        try
        {
            return await commandTask;
        }
        finally
        {
            await service.RequestShutdownAsync();
            await serviceTask.WaitAsync(TimeSpan.FromSeconds(5));
        }
    }

    private protected async Task<CliResult> RunWithLateStartingMarkerAsync(
        TimeSpan markerDelay,
        TimeSpan startupDelay)
    {
        await using var daemonMutex = await HeldMutex.AcquireAsync(
            DaemonAutoStart.GetDaemonMutexName(_testPipeName));
        using var service = CreateController();
        var commandTask = CliProcessHelper.RunAsync(
            "service start",
            timeoutMs: 42000,
            environmentVariables: TestEnv);

        await Task.Delay(markerDelay);
        await using var startingMarker = await HeldMutex.AcquireAsync(
            GetDaemonStartingMarkerName(_testPipeName));
        await Task.Delay(startupDelay - markerDelay);
        var serviceTask = Task.Run(() => service.RunAsync(_testPipeName));
        try
        {
            return await commandTask;
        }
        finally
        {
            await service.RequestShutdownAsync();
            await serviceTask.WaitAsync(TimeSpan.FromSeconds(5));
        }
    }

    private protected static string GetDaemonStartingMarkerName(string pipeName) =>
        DaemonAutoStart.GetDaemonStartingMarkerName(pipeName);

    private protected static ExcelController CreateController() =>
        new(launcher: new ProductProcessLauncher(CliProcessHelper.GetExePath(), []));

    private void KillDaemon()
    {
        if (_daemonProcess is null || _daemonProcess.HasExited) return;

        try
        {
            _daemonProcess.Kill(entireProcessTree: true);
            _daemonProcess.WaitForExit(TimeSpan.FromSeconds(5));
            _output.WriteLine($"Killed daemon PID {_daemonProcess.Id}");
        }
        catch (Exception ex)
        {
            _output.WriteLine($"Failed to kill daemon: {ex.Message}");
        }
        finally
        {
            _daemonProcess.Dispose();
        }
    }

    private protected sealed class StalledPipeServer : IAsyncDisposable
    {
        private readonly string _pipeName;
        private readonly ITestOutputHelper _output;
        private readonly TimeSpan _listenDelay;
        private readonly CancellationTokenSource _cts = new();
        private readonly TaskCompletionSource _listeningTcs = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource _connectedTcs = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly Task _serverTask;
        private NamedPipeServerStream? _server;

        public StalledPipeServer(
            string pipeName,
            ITestOutputHelper output,
            TimeSpan? listenDelay = null)
        {
            _pipeName = ServiceClient.GetControlPipeName(pipeName);
            _output = output;
            _listenDelay = listenDelay ?? TimeSpan.Zero;
            _serverTask = RunAsync();
        }

        public Task StartAsync() => _listeningTcs.Task;

        public Task WaitForConnectionAsync() => _connectedTcs.Task;

        public async ValueTask DisposeAsync()
        {
            _cts.Cancel();

            if (_server != null)
            {
                try
                {
                    await _server.DisposeAsync();
                }
                catch
                {
                }
            }

            try
            {
                await _serverTask;
            }
            catch (OperationCanceledException)
            {
            }

            _cts.Dispose();
        }

        private async Task RunAsync()
        {
            try
            {
                await Task.Delay(_listenDelay, _cts.Token);
                _server = ServiceSecurity.CreateSecureServer(_pipeName);
                _listeningTcs.TrySetResult();
                _output.WriteLine($"Stalled pipe server listening on {_pipeName}");

                await _server.WaitForConnectionAsync(_cts.Token);
                _connectedTcs.TrySetResult();
                _output.WriteLine("Stalled pipe server accepted a connection");

                await Task.Delay(Timeout.InfiniteTimeSpan, _cts.Token);
            }
            catch (OperationCanceledException)
            {
            }
            finally
            {
                if (_server != null)
                {
                    try
                    {
                        if (_server.IsConnected)
                        {
                            _server.Disconnect();
                        }
                    }
                    catch
                    {
                    }

                    await _server.DisposeAsync();
                    _server = null;
                }
            }
        }
    }

    private protected sealed class HeldMutex : IAsyncDisposable
    {
        private readonly string _mutexName;
        private readonly TaskCompletionSource _acquiredTcs = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly ManualResetEventSlim _releaseSignal = new(false);
        private readonly Thread _thread;
        private Mutex? _mutex;

        private HeldMutex(string mutexName)
        {
            _mutexName = mutexName;
            _thread = new Thread(ThreadMain)
            {
                IsBackground = true,
                Name = $"HeldMutex-{mutexName}"
            };
            _thread.Start();
        }

        public static async Task<HeldMutex> AcquireAsync(string mutexName)
        {
            var heldMutex = new HeldMutex(mutexName);
            await heldMutex._acquiredTcs.Task;
            return heldMutex;
        }

        public ValueTask DisposeAsync()
        {
            _releaseSignal.Set();
            _thread.Join(TimeSpan.FromSeconds(5));
            _releaseSignal.Dispose();
            return ValueTask.CompletedTask;
        }

        private void ThreadMain()
        {
            try
            {
                _mutex = new Mutex(initiallyOwned: true, _mutexName, out bool createdNew);
                if (!createdNew)
                {
                    throw new InvalidOperationException($"Failed to acquire unique test mutex '{_mutexName}'.");
                }

                _acquiredTcs.TrySetResult();
                _releaseSignal.Wait();
                _mutex.ReleaseMutex();
            }
            catch (Exception ex)
            {
                _acquiredTcs.TrySetException(ex);
            }
            finally
            {
                _mutex?.Dispose();
            }
        }
    }
}
