using Sbroenne.ExcelMcp.Service;

namespace Sbroenne.ExcelMcp.CLI.Infrastructure;

internal static class DaemonConnectionPolicy
{
    internal const string RunningState = "running";
    internal const string StartingState = "starting";
    internal const string StoppedState = "stopped";
    internal const string UnresponsiveState = "unresponsive";

    internal static readonly TimeSpan InitialProbeTimeout = TimeSpan.FromSeconds(2);
    internal static readonly TimeSpan StoppedConnectTimeout = TimeSpan.FromMilliseconds(100);
    internal static readonly TimeSpan ControlTimeout = TimeSpan.FromSeconds(10);
    internal static readonly TimeSpan StartupReadyTimeout = TimeSpan.FromSeconds(30);

    internal static async Task<ServiceResponse> SendControlRequestAsync(
        string pipeName,
        ServiceRequest request,
        CancellationToken cancellationToken,
        TimeSpan? timeout = null,
        TimeSpan? connectTimeout = null)
    {
        var effectiveTimeout = timeout ?? ControlTimeout;
        using var client = new ServiceClient(
            pipeName,
            connectTimeout: connectTimeout ?? effectiveTimeout,
            requestTimeout: effectiveTimeout,
            useControlEndpoint: true);
        return await client.SendAsync(
            request,
            effectiveTimeout,
            cancellationToken);
    }

    internal static Task<ServiceResponse> SendObservedControlRequestAsync(
        string pipeName,
        ServiceRequest request,
        CancellationToken cancellationToken,
        TimeSpan? timeout = null) =>
        SendObservedControlRequestAsync(
            request.Command,
            timeout ?? ControlTimeout,
            () => ObserveControlEndpoint(pipeName),
            (remaining, connectTimeout) => SendControlRequestAsync(
                pipeName, request, cancellationToken, remaining, connectTimeout));

    internal static async Task<ServiceResponse> SendObservedControlRequestAsync(
        string command,
        TimeSpan timeout,
        Func<DaemonObservation> observe,
        Func<TimeSpan, TimeSpan?, Task<ServiceResponse>> send)
    {
        var deadline = OperationDeadline.Start(timeout);
        var observation = observe();
        var response = await send(
            deadline.Remaining,
            observation.IsStopped ? StoppedConnectTimeout : null);

        // A startup marker can appear during the probe, but a lost shutdown response
        // cannot establish whether the first daemon already received the request.
        if (!string.Equals(command, "service.shutdown", StringComparison.OrdinalIgnoreCase)
            && observation.IsStopped
            && IsTransportFailure(response)
            // A partial reply belongs to the original request, even if a new daemon is ready.
            && response.PartialState is null
            && !observe().IsStopped)
        {
            var remaining = deadline.Remaining;
            if (remaining > TimeSpan.Zero)
            {
                return await send(remaining, null);
            }
        }

        return response;
    }

    internal static bool IsTransportFailure(ServiceResponse response) =>
        string.Equals(response.ErrorCategory, "Timeout", StringComparison.OrdinalIgnoreCase)
        || string.Equals(response.ErrorCategory, "ServiceUnavailable", StringComparison.OrdinalIgnoreCase);

    internal static DaemonObservation Observe(string pipeName)
    {
        return Observe(
            () => DaemonAutoStart.IsDaemonStartupInProgress(pipeName),
            () => DaemonAutoStart.IsDaemonMutexHeld(pipeName));
    }

    internal static DaemonObservation Observe(
        Func<bool> startupMarkerProbe,
        Func<bool> daemonProbe)
    {
        ArgumentNullException.ThrowIfNull(startupMarkerProbe);
        ArgumentNullException.ThrowIfNull(daemonProbe);

        var startupInProgress = startupMarkerProbe();
        var daemonRunning = daemonProbe();
        startupInProgress = DaemonAutoStart.RecheckStartupAfterDaemonObservation(
            startupInProgress,
            startupMarkerProbe);
        return new DaemonObservation(daemonRunning, startupInProgress);
    }

    private static DaemonObservation ObserveControlEndpoint(string pipeName)
    {
        var observation = Observe(pipeName);
        // An embedded controller can serve requests without the CLI's mutex.
        // Its busy endpoint rules out a fast, successful "stopped" response.
        return observation.IsStopped && DaemonAutoStart.ControlPipeExists(pipeName)
            ? observation with { DaemonRunning = true }
            : observation;
    }

    internal static DaemonFailureState ResolveFailureState(
        string pipeName,
        ServiceResponse response)
    {
        if (!IsTransportFailure(response))
        {
            return new DaemonFailureState(RunningState, Running: true);
        }

        var observation = ObserveControlEndpoint(pipeName);
        if (observation.StartupInProgress)
        {
            return new DaemonFailureState(StartingState, Running: false);
        }

        if (observation.IsStopped)
        {
            return new DaemonFailureState(StoppedState, Running: false);
        }

        return new DaemonFailureState(UnresponsiveState, Running: true);
    }

    internal readonly record struct DaemonObservation(
        bool DaemonRunning,
        bool StartupInProgress)
    {
        internal bool IsStopped => !DaemonRunning && !StartupInProgress;
    }

    internal readonly record struct DaemonFailureState(string Name, bool Running);
}
