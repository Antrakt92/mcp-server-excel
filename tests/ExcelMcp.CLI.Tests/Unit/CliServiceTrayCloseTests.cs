using Sbroenne.ExcelMcp.CLI.Infrastructure;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Service;
using Xunit;

namespace Sbroenne.ExcelMcp.CLI.Tests.Unit;

[Collection("Sequential")]
[Trait("Layer", "CLI")]
[Trait("Category", "Integration")]
[Trait("Feature", "ServiceDaemon")]
[Trait("Speed", "Medium")]
[Trait("RequiresExcel", "false")]
public sealed class CliServiceTrayCloseTests
{
    [Theory(Timeout = 15000)]
    [InlineData(true, 0L, ToolTipIcon.Info, "saved and closed")]
    [InlineData(false, 0L, ToolTipIcon.Info, "without saving")]
    [InlineData(true, 0xC0000409L, ToolTipIcon.Warning, "abnormal")]
    [InlineData(true, null, ToolTipIcon.Warning, "unverified")]
    [InlineData(false, 0xC0000409L, ToolTipIcon.Warning, "abnormal")]
    public async Task SingleClose_DistinguishesSaveFromExcelExit(bool save, long? code, ToolTipIcon severity, string text)
    {
        var calls = new List<(string, bool)>();
        var notices = new List<(string Text, ToolTipIcon Icon)>();
        await CliServiceTrayTestHost.RunAsync(
            () => new CliServiceTray(() => [],
                (id, requested) =>
                {
                    calls.Add((id, requested));
                    return Task.FromResult(Closed(requested, (uint?)code));
                },
                prior => Task.FromResult(prior.ShutdownReport(null)),
                notify: (_, message, icon) => notices.Add((message, icon))),
            tray => tray.CloseSessionAsync("a", save));

        Assert.Equal([("a", save)], calls);
        var notice = Assert.Single(notices);
        Assert.Equal(severity, notice.Icon);
        Assert.Contains(text, notice.Text, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(save ? "saved" : "without saving", notice.Text, StringComparison.OrdinalIgnoreCase);
    }

    [Theory(Timeout = 15000)]
    [InlineData(DialogResult.Cancel)]
    [InlineData(DialogResult.Yes)]
    [InlineData(DialogResult.No)]
    public async Task CloseAll_RequiresChoiceForListedSessionsAndKeepsFirstWarning(DialogResult choice)
    {
        var sessions = new List<SessionDescriptor> { new("a", "a.xlsx"), new("b", "b.xlsx", IsAttached: true) };
        var calls = new List<(string, bool)>();
        var notices = new List<(string Text, ToolTipIcon Icon)>();
        var prompts = new List<string>();
        await CliServiceTrayTestHost.RunAsync(
            () => new CliServiceTray(() => sessions,
                (id, save) =>
                {
                    calls.Add((id, save));
                    return Task.FromResult(Closed(save, id == "a" ? 0xC0000409u : 0u));
                },
                prior => Task.FromResult(prior.ShutdownReport(null)),
                (message, _, _, _) =>
                {
                    prompts.Add(message);
                    sessions.Add(new("c", "c.xlsx"));
                    return choice;
                },
                (_, message, icon) => notices.Add((message, icon))),
            tray => tray.CloseAllSessionsAsync());

        if (choice == DialogResult.Cancel)
        {
            Assert.Empty(calls);
            Assert.Empty(notices);
        }
        else
        {
            var save = choice == DialogResult.Yes;
            Assert.Equal([("a", save), ("b", save)], calls);
            var notice = Assert.Single(notices);
            Assert.Equal(ToolTipIcon.Warning, notice.Icon);
            Assert.Contains("abnormal", notice.Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("a.xlsx", notice.Text, StringComparison.Ordinal);
            Assert.Contains(save ? "saved" : "without saving", notice.Text, StringComparison.OrdinalIgnoreCase);
        }
        var prompt = Assert.Single(prompts);
        Assert.Contains("without saving", prompt, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("attached", prompt, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("b.xlsx", prompt, StringComparison.Ordinal);
    }

    [Theory(Timeout = 15000)]
    [InlineData("single")]
    [InlineData("all")]
    [InlineData("exit")]
    public async Task SaveWithoutConfirmation_StopsBeforeNextCloseOrShutdown(string action)
    {
        var calls = new List<string>();
        var notices = new List<(string Text, ToolTipIcon Icon)>();
        await CliServiceTrayTestHost.RunAsync(
            () => new CliServiceTray(() => [new("a", "a.xlsx"), new("b", "b.xlsx"), new("c", "c.xlsx")],
                (id, save) =>
                {
                    calls.Add(id);
                    return Task.FromResult(id == "a" ? Closed(save, null) : new ServiceResponse { Success = true });
                },
                prior =>
                {
                    calls.Add("shutdown");
                    return Task.FromResult<string?>(null);
                },
                (_, _, _, _) => DialogResult.Yes,
                (_, message, icon) => notices.Add((message, icon))),
            tray => action switch
            {
                "single" => tray.CloseSessionAsync("b", true),
                "all" => tray.CloseAllSessionsAsync(),
                _ => tray.ExitServiceAsync()
            });

        Assert.Equal<string>(action == "single" ? ["b"] : ["a", "b"], calls);
        var notice = Assert.Single(notices);
        Assert.Equal(ToolTipIcon.Error, notice.Icon);
        Assert.Contains("did not confirm", notice.Text, StringComparison.OrdinalIgnoreCase);
        if (action != "single")
        {
            Assert.Contains("unverified", notice.Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("b.xlsx", notice.Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("1 not attempted", notice.Text, StringComparison.OrdinalIgnoreCase);
        }
    }

    [Fact(Timeout = 15000)]
    public async Task Exit_KeepsWarningFromEarlierSaveWhenShutdownAlsoHasAReport()
    {
        var notices = new List<(string Title, string Text, ToolTipIcon Icon)>();
        var calls = new List<string>();
        await CliServiceTrayTestHost.RunAsync(
            () => new CliServiceTray(() => [new("a", "a.xlsx"), new("b", "b.xlsx")],
                (id, save) =>
                {
                    calls.Add(id);
                    return Task.FromResult(Closed(save, id == "a" ? 0xC0000409u : 0u));
                },
                prior =>
                {
                    calls.Add("shutdown");
                    return Task.FromResult(prior.ShutdownReport("Other worker still running."));
                },
                (_, _, _, _) => DialogResult.Yes,
                (title, message, icon) => notices.Add((title, message, icon))),
            tray => tray.ExitServiceAsync());

        Assert.Equal(["a", "b", "shutdown"], calls);
        var notice = Assert.Single(notices);
        Assert.Equal(ToolTipIcon.Warning, notice.Icon);
        Assert.Contains("abnormal", notice.Text, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Other worker", notice.Text, StringComparison.Ordinal);
        Assert.DoesNotContain("left open", notice.Title, StringComparison.OrdinalIgnoreCase);
    }

    [Fact(Timeout = 15000)]
    public async Task SingleClose_WhenAnotherClientAlreadySaved_DoesNotClaimDiscard()
    {
        var notices = new List<string>();
        await CliServiceTrayTestHost.RunAsync(
            () => new CliServiceTray(() => [],
                (id, _) => Task.FromResult(ExcelMcpService.AlreadyClosedResponse(
                    new ServiceRequest { Command = "session.close", SessionId = id }, saved: true)),
                prior => Task.FromResult(prior.ShutdownReport(null)),
                notify: (_, message, _) => notices.Add(message)),
            tray => tray.CloseSessionAsync("a", false));

        var notice = Assert.Single(notices);
        Assert.Contains("already closed", notice, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("saved", notice, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("without saving", notice, StringComparison.OrdinalIgnoreCase);
    }

    [Theory(Timeout = 15000)]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ExitDuringCloseAll_AccountsForLiveCloseWithoutStartingLaterOnes(bool lateReply)
    {
        var stopping = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var finishStop = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var entered = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var calls = new List<string>();
        string? recorded = null;
        await CliServiceTrayTestHost.RunAsync(
            () => new CliServiceTray(() => [new("a", "a.xlsx"), new("b", "b.xlsx"), new("c", "c.xlsx")],
                async (id, save) =>
                {
                    calls.Add(id);
                    if (id == "b")
                    {
                        entered.SetResult();
                        await release.Task.WaitAsync(TimeSpan.FromSeconds(5));
                    }
                    return id == "a" ? Closed(save, 0xC0000409u) : Closed(save, 0xC0000005u, 73);
                },
                async prior =>
                {
                    stopping.SetResult();
                    await finishStop.Task.WaitAsync(TimeSpan.FromSeconds(5));
                    return recorded = prior.ShutdownReport(null);
                },
                (_, _, _, _) => DialogResult.Yes, (_, _, _) => { }),
            async tray =>
            {
                var closing = tray.CloseAllSessionsAsync();
                await entered.Task.WaitAsync(TimeSpan.FromSeconds(3));
                var exit = tray.ExitServiceAsync();
                try
                {
                    await stopping.Task.WaitAsync(TimeSpan.FromSeconds(3));
                    Assert.False(closing.IsCompleted);
                    if (lateReply)
                    {
                        release.SetResult();
                        await closing;
                    }
                    finishStop.SetResult();
                    await exit.WaitAsync(TimeSpan.FromSeconds(3));
                }
                finally
                {
                    release.TrySetResult();
                    finishStop.TrySetResult();
                    await Task.WhenAll(closing, exit);
                }
            });

        Assert.Contains("0xC0000409", recorded);
        Assert.Contains("123456789012345678", recorded);
        Assert.Contains("PID 42", recorded);
        if (lateReply)
        {
            Assert.Contains("PID 73", recorded);
            Assert.Contains("0xC0000005", recorded);
            Assert.DoesNotContain("pending", recorded, StringComparison.OrdinalIgnoreCase);
        }
        else
        {
            Assert.Contains("Session b", recorded);
            Assert.Contains("pending", recorded, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("0xC0000005", recorded);
        }
        Assert.Contains("1 not attempted", recorded);
        Assert.DoesNotContain(".xlsx", recorded);
        Assert.DoesNotContain("Sessions saved and closed", recorded);
        Assert.Equal(["a", "b"], calls);
    }

    [Theory(Timeout = 15000)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    [InlineData(false, false)]
    public async Task RecordingFailure_RetainsTheVerifiedWorkbookOutcomeAndStops(bool confirmed, bool twice)
    {
        var notices = new List<(string Text, ToolTipIcon Icon)>();
        var calls = new List<string>();
        var close = new ServiceRequest { Command = "session.close", SessionId = "a", Args = """{"save":true}""" };
        var original = confirmed ? Closed(true, 0xC0000409u) : new ServiceResponse { Success = true };
        var failure = original.WithCompletionFailure(close, new IOException("Synthetic worker recording failure."));
        if (twice)
            failure = failure.WithCompletionFailure(close, new IOException("Synthetic controller recording failure."));
        await CliServiceTrayTestHost.RunAsync(
            () => new CliServiceTray(() => [new("a", "a.xlsx"), new("b", "b.xlsx")],
                (id, _) =>
                {
                    calls.Add(id);
                    return Task.FromResult(failure);
                },
                _ => Task.FromResult<string?>(null),
                (_, _, _, _) => DialogResult.Yes,
                (_, message, icon) => notices.Add((message, icon))),
            tray => tray.CloseAllSessionsAsync());

        Assert.Equal(["a"], calls);
        var notice = Assert.Single(notices);
        Assert.Equal(ToolTipIcon.Error, notice.Icon);
        Assert.Contains("1 not attempted", notice.Text, StringComparison.OrdinalIgnoreCase);
        if (confirmed)
        {
            Assert.Contains("saved and closed", notice.Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("abnormal", notice.Text, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("0 closed", notice.Text);
        }
        else
            Assert.DoesNotContain("saved and closed", notice.Text, StringComparison.OrdinalIgnoreCase);
    }

    private static ServiceResponse Closed(bool save, uint? code, int pid = 42) =>
        ExcelMcpService.WithExitObservation(save ? """{"saved":true}""" : null,
            new ExcelNativeProcessObservation(new ExcelProcessIdentity(pid, 123456789012345678),
                ExcelNativeProcessState.Exited, code, null));
}
