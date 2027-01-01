using System.Collections.Concurrent;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Tests.Shared;
using Xunit;

namespace Sbroenne.ExcelMcp.ComInterop.Tests.Integration;

internal sealed class OwnedExcelProcessScope : IDisposable
{
    private static readonly AsyncLocal<OwnedExcelProcessScope?> Current = new();
    private readonly OwnedExcelProcessScope? _previous = Current.Value;
    private readonly ConcurrentDictionary<ExcelProcessIdentity, byte> _owned = new();

    internal ExcelProcessIdentity[] Identities => _owned.Keys.ToArray();

    internal OwnedExcelProcessScope()
    {
        Current.Value = this;
        SessionManager.ExcelProcessIdentityTracked += OnTracked;
    }

    private void OnTracked(ExcelProcessIdentity identity)
    {
        if (ReferenceEquals(Current.Value, this))
        {
            _owned.TryAdd(identity, 0);
        }
    }

    internal void AssertAllExited(bool expectProcess = true)
    {
        if (expectProcess)
        {
            Assert.NotEmpty(_owned);
        }

        var failure = TestRunExcelLeftoverCheck.Current.FindScopeFailure(Identities);
        Assert.True(failure is null, $"Owned Excel processes exited abnormally or survived shutdown. {failure?.Message}");
    }

    public void Dispose()
    {
        SessionManager.ExcelProcessIdentityTracked -= OnTracked;
        Current.Value = _previous;
    }
}
