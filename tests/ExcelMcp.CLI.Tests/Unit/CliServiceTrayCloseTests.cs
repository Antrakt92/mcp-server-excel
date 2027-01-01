using System.Reflection;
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
    private const BindingFlags InstanceMember = BindingFlags.NonPublic | BindingFlags.Instance;

    private static ContextMenuStrip TrayMenu(CliServiceTray tray) =>
        Assert.IsType<ContextMenuStrip>(typeof(CliServiceTray).GetField("_contextMenu", InstanceMember)?.GetValue(tray));

    [Theory(Timeout = 15000)]
    [InlineData(true, 0L, ToolTipIcon.Info, "saved and closed")]
    [InlineData(false, 0L, ToolTipIcon.Info, "without saving")]
    [InlineData(true, 0xC0000409L, ToolTipIcon.Warning, "abnormal")]
    [InlineData(true, null, ToolTipIcon.Warning, "unverified")]
    [InlineData(false, 0xC0000409L, ToolTipIcon.Warning, "abnormal")]
    public async Task SingleClose_DistinguishesSaveFromExcelExit(bool save, long? code, ToolTipIcon severity, string text)
    {
        var session = new SessionDescriptor("a", "a.xlsx");
        var calls = new List<(string, bool)>();
        var prompts = new List<string>();
        var notices = new List<(string Text, ToolTipIcon Icon)>();
        await CliServiceTrayTestHost.RunAsync(
            () => new CliServiceTray(() => [session],
                (session, requested) =>
                {
                    calls.Add((session.SessionId, requested));
                    return Task.FromResult(Closed(requested, (uint?)code));
                },
                prior => Task.FromResult(prior.ShutdownReport(null)),
                (message, _, _, _) => { prompts.Add(message); return save ? DialogResult.Yes : DialogResult.No; },
                notify: (_, message, icon) => notices.Add((message, icon))),
            tray => tray.PromptCloseAsync(session));

        Assert.Contains("a.xlsx", Assert.Single(prompts), StringComparison.Ordinal);
        Assert.Equal([("a", save)], calls);
        var notice = Assert.Single(notices);
        Assert.Equal(severity, notice.Icon);
        Assert.Contains(text, notice.Text, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(save ? "saved" : "without saving", notice.Text, StringComparison.OrdinalIgnoreCase);
        if (severity == ToolTipIcon.Warning)
            Assert.Contains("a.xlsx", notice.Text, StringComparison.Ordinal);
    }

    [Theory(Timeout = 15000)]
    [InlineData(DialogResult.Cancel)]
    [InlineData(DialogResult.No)]
    [InlineData(DialogResult.Yes)]
    public async Task SingleClose_AttachedMenuItemIdentifiesTheWorkbookAndRejectsChangedOwnership(DialogResult choice)
    {
        var sessions = new List<SessionDescriptor>
        {
            new("a", Path.Join("Drafts", "R&D.xlsx")),
            new("b", Path.Join("Final", "R&D.xlsx"), IsAttached: true)
        };
        var calls = new List<string>();
        var prompts = new List<string>();
        var notices = new List<(string Message, ToolTipIcon Kind)>();
        await CliServiceTrayTestHost.RunAsync(
            () => new CliServiceTray(() => sessions,
                (session, save) => { calls.Add(session.SessionId); return Task.FromResult(Closed(save, 0)); },
                _ => Task.FromResult<string?>(null),
                (message, title, buttons, icon) =>
                {
                    Assert.Equal("Close Session", title);
                    Assert.Equal(MessageBoxButtons.YesNoCancel, buttons);
                    Assert.Equal(MessageBoxIcon.Warning, icon);
                    prompts.Add(message);
                    if (choice != DialogResult.Cancel)
                        sessions[1] = sessions[1] with { IsAttached = false };
                    return choice;
                },
                (_, message, kind) => notices.Add((message, kind))),
            tray =>
            {
                // Invoke the actual menu command without showing a menu or a message box.
                var menu = TrayMenu(tray);
                var rows = Assert.IsType<ToolStripMenuItem>(menu.Items[0]).DropDownItems;
                var item = Assert.IsType<ToolStripMenuItem>(rows[1]);
                Assert.Contains("Drafts", rows[0].Text, StringComparison.Ordinal);
                Assert.Contains("Final", item.Text, StringComparison.Ordinal);
                Assert.Contains("R&&D.xlsx", item.Text, StringComparison.Ordinal);
                Assert.Contains("attached", item.Text, StringComparison.OrdinalIgnoreCase);
                Assert.Contains("R&D.xlsx", item.AccessibleName, StringComparison.Ordinal);
                Assert.Contains("Final", item.AccessibleDescription, StringComparison.Ordinal);
                item.DropDownItems[0].PerformClick();
                return Task.CompletedTask;
            });

        var prompt = Assert.Single(prompts);
        Assert.Contains("R&D.xlsx", prompt, StringComparison.Ordinal);
        Assert.Contains("Final", prompt, StringComparison.Ordinal);
        Assert.Contains("attached", prompt, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Yes saves", prompt, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("No closes without saving", prompt, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Cancel keeps", prompt, StringComparison.OrdinalIgnoreCase);
        Assert.Empty(calls);
        if (choice == DialogResult.Cancel)
            Assert.Empty(notices);
        else
        {
            var notice = Assert.Single(notices);
            Assert.Equal(ToolTipIcon.Error, notice.Kind);
            Assert.Contains("changed", notice.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Final", notice.Message, StringComparison.Ordinal);
        }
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
                (session, save) =>
                {
                    calls.Add((session.SessionId, save));
                    return Task.FromResult(Closed(save, session.SessionId == "a" ? 0xC0000409u : 0u));
                },
                prior => Task.FromResult(prior.ShutdownReport(null)),
                (message, _, _, _) =>
                {
                    prompts.Add(message);
                    sessions.Add(new("c", "c.xlsx"));
                    return choice;
                },
                (_, message, icon) => notices.Add((message, icon))),
            tray =>
            {
                sessions.Add(new("later", "later.xlsx"));
                return tray.CloseAllSessionsAsync();
            });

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
        Assert.DoesNotContain("later.xlsx", prompt, StringComparison.Ordinal);
    }

    [Fact(Timeout = 15000)]
    public async Task CloseAll_DistinguishesSameNameAndAttachedWorkbookBeforeDiscard()
    {
        var prompts = new List<string>();
        var requests = new List<string>();
        var notices = new List<string>();
        var root = Path.GetTempPath();
        var menuVisible = false;
        List<SessionDescriptor> sessions =
        [
            new("north", Path.Join(root, "Drafts", "R&D.xlsx")),
            new("south", Path.Join(root, "Final", "R&D.xlsx"), IsAttached: true)
        ];
        await CliServiceTrayTestHost.RunAsync(
            () => new CliServiceTray(() => sessions,
                (session, save) => { requests.Add(session.SessionId); return Task.FromResult(Closed(save, 0)); },
                prior => Task.FromResult(prior.ShutdownReport(null)),
                (text, _, _, _) => { prompts.Add(text); return DialogResult.Cancel; },
                (_, message, _) => notices.Add(message),
                isMenuVisible: () => menuVisible),
            tray =>
            {
                // Exercise the real event handlers without displaying a popup or moving focus.
                var menu = TrayMenu(tray);
                var timer = Assert.IsType<System.Windows.Forms.Timer>(
                    typeof(CliServiceTray).GetField("_refreshTimer", InstanceMember)?.GetValue(tray));
                var tick = timer.GetType().GetMethod("OnTick", InstanceMember)!;
                var opening = typeof(ToolStripDropDown).GetMethod("OnOpening", InstanceMember)!;
                var rows = Assert.IsType<ToolStripMenuItem>(menu.Items[0]).DropDownItems;
                sessions.Reverse();
                tick.Invoke(timer, [EventArgs.Empty]);
                Assert.Contains("Final", rows[0].Text, StringComparison.Ordinal);
                sessions.Reverse();
                opening.Invoke(menu, [new System.ComponentModel.CancelEventArgs()]);
                menuVisible = true;
                var selected = Assert.IsType<ToolStripMenuItem>(rows[1]);
                Assert.Contains("Final", selected.Text, StringComparison.Ordinal);
                var close = selected.DropDownItems[0];
                sessions.Reverse();
                sessions.Add(new("east", Path.Join(root, "E", "Copies", "R&D.xlsx")));
                sessions.Add(new("west", Path.Join(root, "W", "Copies", "R&D.xlsx")));
                tick.Invoke(timer, [EventArgs.Empty]);
                tick.Invoke(timer, [EventArgs.Empty]);
                Assert.Same(selected, rows[1]);
                Assert.Same(close, selected.DropDownItems[0]);
                Assert.Contains("Final", selected.Text, StringComparison.Ordinal);

                menuVisible = false;
                opening.Invoke(menu, [new System.ComponentModel.CancelEventArgs()]);
                Assert.Contains("Final", rows[0].Text, StringComparison.Ordinal);
                Assert.Contains("Drafts", rows[1].Text, StringComparison.Ordinal);
                Assert.Contains("east", rows[2].Text, StringComparison.Ordinal);
                Assert.Contains("west", rows[3].Text, StringComparison.Ordinal);
                return tray.CloseAllSessionsAsync();
            });

        var prompt = Assert.Single(prompts);
        Assert.Contains("Drafts", prompt, StringComparison.Ordinal);
        Assert.Contains("Final", prompt, StringComparison.Ordinal);
        Assert.Contains("east", prompt, StringComparison.Ordinal);
        Assert.Contains("west", prompt, StringComparison.Ordinal);
        Assert.Contains("R&D.xlsx", prompt, StringComparison.Ordinal);
        Assert.Contains("attached", prompt, StringComparison.OrdinalIgnoreCase);
        Assert.Empty(requests);
        Assert.Empty(notices);
    }

    [Theory(Timeout = 15000)]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public async Task CloseAll_StopsAtChangedSelection(bool duringFirstClose, bool exit)
    {
        var second = new SessionDescriptor("b", "second.xlsx");
        var calls = new List<string>();
        var notices = new List<(string Message, ToolTipIcon Kind)>();
        void Replace() => second = second with { FilePath = "changed.xlsx" };
        await CliServiceTrayTestHost.RunAsync(
            () => new CliServiceTray(() => [new("a", "first.xlsx"), second],
                (session, save) =>
                {
                    calls.Add(session.SessionId);
                    if (duringFirstClose && session.SessionId == "a") Replace();
                    return Task.FromResult(Closed(save, 0xC0000409u));
                },
                _ => { calls.Add("shutdown"); return Task.FromResult<string?>(null); },
                (_, _, _, _) =>
                {
                    if (!duringFirstClose) Replace();
                    return exit ? DialogResult.Yes : DialogResult.No;
                },
                (_, message, kind) => notices.Add((message, kind))),
            tray => exit ? tray.ExitServiceAsync() : tray.CloseAllSessionsAsync());

        Assert.Equal<string>(duringFirstClose ? ["a"] : [], calls);
        var notice = Assert.Single(notices);
        Assert.Equal(ToolTipIcon.Error, notice.Kind);
        Assert.Contains("second.xlsx", notice.Message, StringComparison.Ordinal);
        Assert.Contains("changed", notice.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(duringFirstClose ? "1 closed" : "0 closed", notice.Message, StringComparison.OrdinalIgnoreCase);
        if (duringFirstClose)
        {
            Assert.Contains("first.xlsx", notice.Message, StringComparison.Ordinal);
            Assert.Contains("abnormal", notice.Message, StringComparison.OrdinalIgnoreCase);
        }
    }

    [Theory(Timeout = 15000)]
    [InlineData(DialogResult.Yes)]
    [InlineData(DialogResult.No)]
    public async Task Exit_DoesNotShutDownAnOwnedSessionAddedAfterTheDecision(DialogResult choice)
    {
        var sessions = new List<SessionDescriptor> { new("a", "a.xlsx") };
        var calls = new List<string>();
        var notices = new List<(string Message, ToolTipIcon Kind)>();
        await CliServiceTrayTestHost.RunAsync(
            () => new CliServiceTray(() => sessions,
                (session, save) =>
                {
                    calls.Add(session.SessionId);
                    sessions.Add(new("b", "b.xlsx"));
                    return Task.FromResult(Closed(save, 0xC0000409u));
                },
                _ => { calls.Add("shutdown"); return Task.FromResult<string?>(null); },
                (_, _, _, _) =>
                {
                    if (choice == DialogResult.No) sessions.Add(new("b", "b.xlsx"));
                    return choice;
                },
                (_, message, kind) => notices.Add((message, kind))),
            tray => tray.ExitServiceAsync());

        Assert.Equal<string>(choice == DialogResult.Yes ? ["a"] : [], calls);
        var notice = Assert.Single(notices);
        Assert.Equal(ToolTipIcon.Error, notice.Kind);
        Assert.Contains("changed", notice.Message, StringComparison.OrdinalIgnoreCase);
        if (choice == DialogResult.Yes)
            Assert.Contains("abnormal", notice.Message, StringComparison.OrdinalIgnoreCase);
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
                (session, save) =>
                {
                    calls.Add(session.SessionId);
                    return Task.FromResult(session.SessionId == "a" ? Closed(save, null) : new ServiceResponse { Success = true });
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
                "single" => tray.PromptCloseAsync(new SessionDescriptor("b", "b.xlsx")),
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
                (session, save) =>
                {
                    calls.Add(session.SessionId);
                    return Task.FromResult(Closed(save, session.SessionId == "a" ? 0xC0000409u : 0u));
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
        var session = new SessionDescriptor("a", "a.xlsx");
        var notices = new List<string>();
        await CliServiceTrayTestHost.RunAsync(
            () => new CliServiceTray(() => [session],
                (session, _) => Task.FromResult(ExcelMcpService.AlreadyClosedResponse(
                    new ServiceRequest { Command = "session.close", SessionId = session.SessionId }, saved: true)),
                prior => Task.FromResult(prior.ShutdownReport(null)),
                (_, _, _, _) => DialogResult.No,
                notify: (_, message, _) => notices.Add(message)),
            tray => tray.PromptCloseAsync(session));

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
                async (session, save) =>
                {
                    calls.Add(session.SessionId);
                    if (session.SessionId == "b")
                    {
                        entered.SetResult();
                        await release.Task.WaitAsync(TimeSpan.FromSeconds(5));
                    }
                    return session.SessionId == "a" ? Closed(save, 0xC0000409u) : Closed(save, 0xC0000005u, 73);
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
                (session, _) =>
                {
                    calls.Add(session.SessionId);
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
