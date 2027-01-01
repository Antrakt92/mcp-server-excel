using System.Collections.Concurrent;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Tests.Shared;

namespace Sbroenne.ExcelMcp.Service.Tests;

/// <summary>
/// Records every Excel process started while the scope is open so a test can fail
/// when normal shutdown left one running or produced an abnormal exit. It never closes or stops Excel.
/// </summary>
internal sealed class TestExcelProcessScope : IDisposable
{
    private readonly ConcurrentDictionary<ExcelProcessIdentity, byte> _identities = new();

    private readonly bool _isolateDiscovery;

    internal TestExcelProcessScope(bool isolateDiscovery = false)
    {
        SessionManager.ExcelProcessIdentityTracked += OnTracked;
        // A nested observer must see the outer fixture. The outer scope also tracks
        // launches in nested scopes and remains responsible for the discovery hook.
        _isolateDiscovery = isolateDiscovery && RunningExcelWindows.FindHookForTests is null;
        if (_isolateDiscovery)
        {
            RunningExcelWindows.FindHookForTests = FindFixtureWindows;
        }
    }

    private RunningExcelWindows.Discovery FindFixtureWindows()
    {
        // Re-enumerate on each call so opens, closes and Save As remain observable.
        var snapshot = RunningExcelWindows.FindNative();
        return new(
            snapshot.Windows.Where(window => _identities.ContainsKey(window.Process)).ToArray(),
            snapshot.Errors.Where(error => error.ProcessId is null ||
                _identities.Keys.Any(identity => identity.ProcessId == error.ProcessId)).ToArray());
    }

    // External workers do not raise the test host's SessionManager event.
    internal void RecordWorkerProcess(ExcelProcessIdentity identity)
    {
        OnTracked(identity);
        TestRunExcelLeftoverCheck.Current.Record(identity);
    }

    internal bool AllExited => _identities.Keys.All(OwnedProcessGuard.TryConfirmExited);

    internal Exception? FindLeftovers() => FindLeftovers(_identities.Keys.ToArray());

    /// <summary>
    /// Returns process failures to the caller so they can be combined with any
    /// earlier failure without skipping the rest of the fixture cleanup.
    /// </summary>
    internal static Exception? FindLeftovers(IReadOnlyCollection<ExcelProcessIdentity> identities)
    {
        try
        {
            return TestRunExcelLeftoverCheck.Current.FindScopeFailure(identities);
        }
        catch (Exception ex)
        {
            return ex;
        }
    }

    public void Dispose()
    {
        if (_isolateDiscovery)
            RunningExcelWindows.FindHookForTests = null;
        SessionManager.ExcelProcessIdentityTracked -= OnTracked;
    }

    private void OnTracked(ExcelProcessIdentity identity) => _identities.TryAdd(identity, 0);
}
