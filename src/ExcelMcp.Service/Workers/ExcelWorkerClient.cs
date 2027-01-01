using System.Globalization;
using System.Diagnostics;
using System.Text.Json.Nodes;
using Sbroenne.ExcelMcp.ComInterop.Session;
using StreamJsonRpc;

namespace Sbroenne.ExcelMcp.Service.Workers;

internal sealed class ExcelWorkerClient
{
    internal static readonly TimeSpan ControlTimeout = TimeSpan.FromSeconds(2);
    internal static readonly TimeSpan StartupTimeout = TimeSpan.FromSeconds(15);
    private readonly WorkerProcess _controller;
    private readonly string _generation;
    private readonly Lock _snapshotLock = new();
    internal WorkerRegistration Registration { get; private set; }
    internal WorkerSnapshot? Snapshot { get; private set; }
    private volatile WorkerStatusFailure? _statusFailure;
    internal string? StatusError
    {
        get => _statusFailure?.Message;
        set => _statusFailure = value is null ? null : new(value);
    }

    internal void ReportStatusFailure(string stage, string message, Exception error) =>
        _statusFailure = WorkerStatusDiagnostic.Capture(stage, message, error);

    internal WorkerStatusFailure? GetStatusFailure(WorkerSnapshot? live, WorkerSnapshot? published) =>
        _statusFailure ?? FromSnapshot(live) ?? FromSnapshot(published);

    private static WorkerStatusFailure? FromSnapshot(WorkerSnapshot? snapshot) =>
        snapshot?.StatusError is { } message ? new(message, snapshot.StatusDiagnostic) : null;

    internal JsonObject? BuildStatusDiagnostic(WorkerSnapshot? fallback = null)
    {
        var live = Snapshot;
        return GetStatusFailure(live, fallback)?.Diagnostic?.ToJson(live?.Registration ?? Registration);
    }

    internal ExcelWorkerClient(WorkerRegistration registration, WorkerProcess controller, string generation)
    {
        Registration = registration;
        _controller = controller;
        _generation = generation;
    }

    internal static ExcelWorkerClient Launch(
        ProductProcessLauncher launcher, WorkerProcess controller, string generation, ExcelProcessIdentity? excel)
    {
        var pipe = $"excelmcp-worker-{Guid.NewGuid():N}";
        using var process = launcher.Start(
        [
            ExcelWorkerHost.Mode, pipe,
            controller.ProcessId.ToString(CultureInfo.InvariantCulture),
            controller.StartedAtUtcFileTime.ToString(CultureInfo.InvariantCulture),
            generation, WorkerRegistry.Build,
            (excel?.ProcessId ?? 0).ToString(CultureInfo.InvariantCulture),
            (excel?.StartedAtUtcFileTime ?? 0).ToString(CultureInfo.InvariantCulture)
        ]);
        return new ExcelWorkerClient(
            new(pipe, WorkerProcess.From(process), controller, generation, WorkerRegistry.Build, excel),
            controller, generation);
    }

    internal async Task InitializeAsync() => RecordSnapshot(await CallAsync(
        rpc => rpc.ClaimAsync(new(_controller, _generation, WorkerRegistry.Build), CancellationToken.None),
        CancellationToken.None, StartupTimeout));

    internal async Task<WorkerSnapshot> ClaimAsync(CancellationToken cancellationToken, Action admitClaim) =>
        RecordSnapshot(await CallAsync(
            rpc =>
            {
                admitClaim();
                return rpc.ClaimAsync(new(_controller, _generation, WorkerRegistry.Build), CancellationToken.None);
            }, CancellationToken.None, ControlTimeout, connectionCancellation: cancellationToken));

    internal async Task<WorkerSnapshot> ReadSnapshotAsync(CancellationToken cancellationToken = default,
        Action<WorkerRegistration>? observe = null) =>
        RecordSnapshot(await CallAsync(rpc => rpc.SnapshotAsync(_generation, cancellationToken),
            cancellationToken, ControlTimeout), observe);

    internal WorkerSnapshot RecordSnapshot(WorkerSnapshot snapshot, Action<WorkerRegistration>? observe = null)
    {
        if (snapshot.Registration.PipeName != Registration.PipeName
            || snapshot.Registration.Worker != Registration.Worker
            || snapshot.Registration.Controller != _controller
            || snapshot.Registration.Generation != _generation
            || snapshot.Registration.Build != WorkerRegistry.Build)
            throw new InvalidOperationException("The Excel worker returned a mismatched process identity or build.");
        // A later poll can be newer than this reply, but it can already refer to another command.
        observe?.Invoke(snapshot.Registration);
        lock (_snapshotLock)
        {
            if (Snapshot is { } current && current.Revision >= snapshot.Revision)
                return current;
            Registration = snapshot.Registration;
            Snapshot = snapshot;
            _statusFailure = FromSnapshot(snapshot);
            return snapshot;
        }
    }

    internal async Task<ServiceResponse> ExecuteAsync(ServiceRequest request, CancellationToken cancellationToken) =>
        (await ExecuteWithAdmissionAsync(request, cancellationToken)).Response;

    internal async Task<WorkerExecution> ExecuteWithAdmissionAsync(ServiceRequest request, CancellationToken cancellationToken,
        Guid? dispatchId = null, Action<WorkerRegistration>? observe = null)
    {
        var operationId = (dispatchId ?? Guid.NewGuid()).ToString("N");
        var execution = await CallAsync(rpc => rpc.ExecuteAsync(
            new(operationId, _generation, request, request.ExpectedCloseTarget), cancellationToken),
            CancellationToken.None, ServiceClient.DefaultRequestTimeout);
        if (execution.HasLateNativeCompletion)
            request.LateWorkerResponse = CallAsync(
                rpc => rpc.ObserveLateCompletionAsync(_generation, operationId, CancellationToken.None),
                CancellationToken.None, ServiceClient.DefaultRequestTimeout);
        return execution with { Snapshot = RecordSnapshot(execution.Snapshot, observe) };
    }

    internal async Task<ServiceResponse> ReleaseAsync(CancellationToken cancellationToken, bool onlyIfEmpty = false,
        Action<string>? onDialog = null)
    {
        var released = await CallAsync(rpc => rpc.ReleaseAsync(_generation, onlyIfEmpty, cancellationToken),
            cancellationToken, TimeSpan.FromSeconds(5));
        RecordSnapshot(released.Snapshot);
        if (released.DialogDetails is { Length: > 0 } details)
            onDialog?.Invoke(details);
        return released.Response;
    }

    internal static async Task<T> AwaitResponseAsync<T>(
        Task<T> response, Task exited, Process process, CancellationToken deadline)
    {
        var completed = await Task.WhenAny(response, exited).WaitAsync(deadline);
        // A release asks the worker to exit after sending its reply. The process
        // signal can arrive before JSON-RPC delivers that reply to this caller.
        // Drain only that handshake within its original deadline, never infer success.
        if (completed == exited && exited.IsCompletedSuccessfully && !response.IsCompleted
            && (typeof(T) != typeof(WorkerRelease) || process.ExitCode != 0))
            throw new IOException($"Excel worker {process.Id} exited while its response was pending (exit code {process.ExitCode}). Its workbook outcome is unconfirmed; no work was repeated.");
        return await response.WaitAsync(deadline);
    }

    private Process OpenWorkerProcess()
    {
        try
        {
            return Process.GetProcessById(Registration.Worker.ProcessId);
        }
        catch (ArgumentException ex)
        {
            throw new IOException($"Excel worker {Registration.Worker.ProcessId} has exited. Its last workbook outcome is unconfirmed; no work was repeated.", ex);
        }
    }

    private async Task<T> CallAsync<T>(
        Func<IExcelWorkerRpc, Task<T>> invoke, CancellationToken cancellationToken, TimeSpan timeout,
        CancellationToken connectionCancellation = default)
    {
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        deadline.CancelAfter(timeout);
        using var process = OpenWorkerProcess();
        if (WorkerProcess.From(process) != Registration.Worker)
            throw new InvalidOperationException("The recorded Excel worker process has been replaced.");
        using var monitor = CancellationTokenSource.CreateLinkedTokenSource(deadline.Token);
        var exited = process.WaitForExitAsync(monitor.Token);
        var invoked = false;
        try
        {
            await using var pipe = ServiceSecurity.CreateClient(Registration.PipeName);
            using (var connectDeadline = connectionCancellation.CanBeCanceled
                ? CancellationTokenSource.CreateLinkedTokenSource(deadline.Token, connectionCancellation) : null)
            {
                var connecting = pipe.ConnectAsync(connectDeadline?.Token ?? deadline.Token);
                if (await Task.WhenAny(connecting, exited) == exited && exited.IsCompletedSuccessfully)
                    throw new IOException($"Excel worker {process.Id} exited before connecting (exit code {process.ExitCode}). Ensure the controller and worker were built together.");
                await connecting;
            }
            WorkerPipeIdentity.VerifyServer(pipe.SafePipeHandle, Registration.Worker);
            var proxy = JsonRpc.Attach<IExcelWorkerRpc>(pipe);
            using var connection = (IDisposable)proxy;
            var response = invoke(proxy);
            invoked = true;
            return await AwaitResponseAsync(response, exited, process, deadline.Token);
        }
        catch (OperationCanceledException ex) when (!cancellationToken.IsCancellationRequested
            && (invoked || !connectionCancellation.IsCancellationRequested))
        {
            throw new TimeoutException("The Excel worker did not respond within the allotted wait. Its work was not repeated or terminated.", ex);
        }
        finally
        {
            await monitor.CancelAsync();
        }
    }
}
