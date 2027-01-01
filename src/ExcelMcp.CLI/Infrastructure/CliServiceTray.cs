using System.Reflection;
using Sbroenne.ExcelMcp.Service;
using System.Runtime.InteropServices;
using Sbroenne.ExcelMcp.ComInterop.Session;

namespace Sbroenne.ExcelMcp.CLI.Infrastructure;

/// <summary>
/// System tray icon for the ExcelMCP CLI daemon process.
/// Shows running sessions and allows closing them or stopping the service.
/// Ported from the old ExcelMcp.Service.ServiceTray with auto-update removed.
/// </summary>
internal sealed class CliServiceTray : IDisposable
{
    private readonly NotifyIcon _notifyIcon;
    private readonly ContextMenuStrip _contextMenu;
    private readonly ToolStripMenuItem _sessionsMenu;
    private readonly Func<IReadOnlyList<SessionDescriptor>> _getSessions;
    private readonly Func<SessionDescriptor, bool, Task<ServiceResponse>> _closeSession;
    private readonly Func<TrayCloseProgress, Task<string?>> _requestShutdown;
    private readonly Func<string, string, MessageBoxButtons, MessageBoxIcon, DialogResult> _showPrompt;
    private readonly Action<string, string, ToolTipIcon> _notify;
    private readonly Func<bool> _isMenuVisible;
    private readonly System.Windows.Forms.Timer _refreshTimer;
    private readonly TaskbarNotificationWindow _taskbarWindow;
    private bool _disposed;
    private DateTime _lastBalloonShown = DateTime.MinValue;
    private SessionDescriptor[] _menuSessions = [];
    private TrayCloseProgress? _pendingClose;
    private bool _exitPending;

    public CliServiceTray(
        Func<IReadOnlyList<SessionDescriptor>> getSessions,
        Func<SessionDescriptor, bool, Task<ServiceResponse>> closeSession,
        Func<TrayCloseProgress, Task<string?>> requestShutdown,
        Func<string, string, MessageBoxButtons, MessageBoxIcon, DialogResult>? showPrompt = null,
        Action<string, string, ToolTipIcon>? notify = null,
        Func<bool>? isMenuVisible = null)
    {
        _getSessions = getSessions;
        _closeSession = closeSession;
        _requestShutdown = requestShutdown;
        _showPrompt = showPrompt ?? ((message, title, buttons, icon) =>
            MessageBox.Show(message, title, buttons, icon, MessageBoxDefaultButton.Button3));
        _notify = notify ?? ShowBalloon;

        _contextMenu = new ContextMenuStrip();
        _isMenuVisible = isMenuVisible ?? (() => _contextMenu.Visible);
        _contextMenu.Opening += (_, _) => RefreshSessionsMenu();

        // Sessions submenu (Alt+S mnemonic)
        _sessionsMenu = new ToolStripMenuItem("&Sessions (0)");
        _sessionsMenu.AccessibleDescription = "Lists active Excel sessions";
        _sessionsMenu.DropDownItems.Add(new ToolStripMenuItem("No active sessions") { Enabled = false });
        _contextMenu.Items.Add(_sessionsMenu);

        _contextMenu.Items.Add(new ToolStripSeparator());

        // About (Alt+A mnemonic)
        var aboutItem = new ToolStripMenuItem("&About...");
        aboutItem.AccessibleDescription = "Show version and project information";
        aboutItem.Click += (_, _) => ShowAbout();
        _contextMenu.Items.Add(aboutItem);

        _contextMenu.Items.Add(new ToolStripSeparator());

        // Exit (Alt+X mnemonic)
        var exitItem = new ToolStripMenuItem("E&xit");
        exitItem.AccessibleDescription = "Stop the ExcelMCP CLI service and exit";
        exitItem.Click += (_, _) => _ = ExitServiceAsync();
        _contextMenu.Items.Add(exitItem);

        // Load icon
        var icon = LoadEmbeddedIcon();

        _notifyIcon = new NotifyIcon
        {
            Icon = icon,
            Text = "ExcelMCP CLI Service",
            ContextMenuStrip = _contextMenu,
            Visible = true
        };

        _notifyIcon.DoubleClick += (_, _) => ShowSessions();

        // Refresh timer
        _refreshTimer = new System.Windows.Forms.Timer { Interval = 2000 };
        _refreshTimer.Tick += (_, _) => RefreshSessionsMenu();
        _refreshTimer.Start();

        // Listen for explorer.exe restarts so we can re-register the tray icon
        _taskbarWindow = new TaskbarNotificationWindow(_notifyIcon);

        RefreshSessionsMenu();

        // Check for updates after a short delay so the UI is responsive at startup
        CheckForUpdateAsync();
    }

    private static Icon LoadEmbeddedIcon()
    {
        var assembly = Assembly.GetExecutingAssembly();
        var resourceName = "Sbroenne.ExcelMcp.CLI.Resources.excelcli.ico";

        using var stream = assembly.GetManifestResourceStream(resourceName);
        if (stream != null)
        {
            return new Icon(stream);
        }

        return SystemIcons.Application;
    }

    /// <summary>
    /// Checks GitHub Releases for a newer version after a 5-second delay and shows a balloon tip if available.
    /// </summary>
    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL001",
        Justification = "Optional tray release notifications must not terminate the service or affect workbook operations when the network or notification UI is unavailable.")]
    private async void CheckForUpdateAsync()
    {
        try
        {
            await Task.Delay(TimeSpan.FromSeconds(5));

            if (_disposed) return;

            var currentVersion = ReleaseVersionChecker.ReadCurrentVersion(typeof(CliServiceTray).Assembly);
            using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(5));
            var latestVersion = await ReleaseVersionChecker.GetLatestVersionAsync(ReleaseVersionChecker.CliUserAgent, cts.Token);

            if (_disposed || latestVersion == null) return;

            if (ReleaseVersionChecker.CompareVersions(currentVersion, latestVersion) < 0)
            {
                ShowBalloon(
                    "Update Available",
                    $"ExcelMCP CLI {latestVersion} is available (current: {currentVersion}).\n" +
                    $"Download: {DistributionInfo.ReleasesUrl}");
            }
        }
        catch
        {
            // Version check should never crash the service
        }
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "Tray refresh failures are logged and shown as status unavailable rather than an empty or healthy session list. This boundary does not change any workbook.")]
    private void RefreshSessionsMenu()
    {
        // Keep the entire open menu stable, including keyboard focus and the selected submenu.
        if (_disposed || _isMenuVisible()) return;

        try
        {
            var sessions = _getSessions().ToArray();

            _sessionsMenu.Text = $"&Sessions ({sessions.Length})";
            _sessionsMenu.DropDownItems.Clear();

            if (sessions.Length == 0)
            {
                _sessionsMenu.DropDownItems.Add(new ToolStripMenuItem("No active sessions") { Enabled = false });
            }
            else
            {
                foreach (var session in sessions)
                {
                    var fileName = TrayCloseProgress.Name(session, sessions);
                    var location = session.FilePath ?? "No saved location";
                    var sessionMenu = new ToolStripMenuItem(fileName.Replace("&", "&&", StringComparison.Ordinal));
                    sessionMenu.AccessibleName = $"Session: {fileName}";
                    sessionMenu.AccessibleDescription = $"Excel session for {fileName}";
                    sessionMenu.ToolTipText = $"Session: {session.SessionId}\nPath: {location}";

                    // Close session with save prompt
                    var closeItem = new ToolStripMenuItem("&Close Session...");
                    closeItem.AccessibleDescription = $"Close {fileName} with option to save";
                    closeItem.Click += (_, _) => _ = PromptCloseAsync(session);
                    sessionMenu.DropDownItems.Add(closeItem);

                    _sessionsMenu.DropDownItems.Add(sessionMenu);
                }

                _sessionsMenu.DropDownItems.Add(new ToolStripSeparator());

                var closeAllItem = new ToolStripMenuItem("Close &All Sessions...");
                closeAllItem.AccessibleDescription = "Choose whether to save changes before closing all active sessions";
                closeAllItem.Click += async (_, _) => await CloseAllSessionsAsync();
                _sessionsMenu.DropDownItems.Add(closeAllItem);
            }

            _menuSessions = sessions;
            _notifyIcon.Text = sessions.Length > 0
                ? $"ExcelMCP CLI - {sessions.Length} session(s)"
                : "ExcelMCP CLI Service";
        }
        catch (Exception ex)
        {
            System.Diagnostics.Trace.TraceError("Could not refresh the tray session list: {0}", ex.GetType().Name);
            _menuSessions = [];
            _sessionsMenu.DropDownItems.Clear();
            _sessionsMenu.Text = "&Sessions (status unavailable)";
            _notifyIcon.Text = "ExcelMCP CLI - status unavailable";
        }
    }

    internal Task CloseAllSessionsAsync() => PromptCloseAsync(null);

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "The tray reports the first failed close together with earlier exit warnings and leaves remaining sessions untouched.")]
    internal async Task PromptCloseAsync(SessionDescriptor? single)
    {
        if (_pendingClose is not null || _exitPending || _disposed) return;
        // A refresh while the prompt is displayed must not change the user's selection.
        SessionDescriptor[] sessions = single is null ? _menuSessions : [single];
        if (sessions.Length == 0) return;
        var progress = _pendingClose = new TrayCloseProgress(_menuSessions);
        try
        {
            var question = single is null
                ? $"Close {sessions.Length} session(s)? This closes attached workbooks in Excel too.\n\n{string.Join("\n", sessions.Select(progress.Name))}"
                : $"Close '{progress.Name(single)}' in Excel?";
            var choice = _showPrompt(
                question + "\n\nYes saves changes before closing. No closes without saving and discards unsaved changes. Cancel keeps all sessions open.",
                single is null ? "Close All Sessions" : "Close Session", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Warning);
            if (choice is not (DialogResult.Yes or DialogResult.No)) return;

            await CloseSelectedAsync(sessions, choice == DialogResult.Yes, progress);
            if (_disposed || _exitPending) return;
            RefreshSessionsMenu();
            _notify(progress.HasWarnings ? "Excel Exit Warning" : "Sessions Closed",
                progress.WithNotice(progress.Summary()),
                progress.HasWarnings ? ToolTipIcon.Warning : ToolTipIcon.Info);
        }
        catch (Exception ex)
        {
            if (!_disposed)
                _notify("Error", progress.WithNotice($"Close stopped. {ex.Message}"), ToolTipIcon.Error);
        }
        finally
        {
            _pendingClose = null;
        }
    }

    private async Task CloseSelectedAsync(SessionDescriptor[] sessions, bool save, TrayCloseProgress progress)
    {
        for (var index = 0; index < sessions.Length; index++)
        {
            // Exit remains responsive during a slow close. Never dispatch the rest after it has started.
            if (_disposed || (_exitPending && _pendingClose is not null)) return;
            VerifySelection(sessions, index, progress);
            var session = sessions[index];
            var remaining = sessions.Length - index - 1;
            progress.Begin(session.SessionId, remaining);
            try
            {
                var response = await Task.Run(() => _closeSession(session, save));
                progress.Record(session, save, response, remaining);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException(
                    $"{progress.Name(session)}. {progress.Closed} closed, {remaining} not attempted. {ex.Message}", ex);
            }
        }
    }

    private void VerifySelection(SessionDescriptor[] sessions, int index, TrayCloseProgress progress)
    {
        var current = _getSessions();
        // Check the whole remaining selection before the first close and again after each await.
        // A session ID can survive Save As or a change of ownership.
        foreach (var session in sessions.Skip(index))
        {
            if (!current.Contains(session))
                throw new InvalidOperationException(
                    $"{progress.Name(session)} changed or is no longer available. {progress.Closed} closed, {sessions.Length - index} not attempted. Reopen the menu.");
        }

        // Service shutdown also acts on saved workbooks outside the explicit close loop.
        if (_exitPending && current.Any(session => !session.IsAttached && !sessions.Contains(session)))
            throw new InvalidOperationException(
                $"The list of workbooks opened by ExcelMCP changed. {progress.Closed} closed. Reopen the menu.");
    }

    private void ShowSessions()
    {
        // Debounce: prevent duplicate balloons when clicking on/near balloon tips
        if ((DateTime.Now - _lastBalloonShown).TotalSeconds < 2)
            return;

        var sessions = _getSessions();
        if (sessions.Count == 0)
        {
            ShowBalloon("ExcelMCP CLI Service", "No active sessions.");
        }
        else
        {
            var message = string.Join("\n", sessions.Select(s =>
                $"• {TrayCloseProgress.Name(s, sessions)}"));
            ShowBalloon($"Active Sessions ({sessions.Count})", message);
        }
    }

    private void ShowBalloon(string title, string message, ToolTipIcon icon = ToolTipIcon.Info)
    {
        _lastBalloonShown = DateTime.Now;
        _notifyIcon.ShowBalloonTip(3000, title, message, icon);
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL001",
        Justification = "Optional version metadata in the About dialog must not terminate the daemon or affect sessions; the dialog remains accurate without release-notification information.")]
    private static async void ShowAbout()
    {
        var version = ReleaseVersionChecker.ReadCurrentVersion(typeof(CliServiceTray).Assembly);

        string? latestVersion = null;
        try
        {
            using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(3));
            latestVersion = await ReleaseVersionChecker.GetLatestVersionAsync(ReleaseVersionChecker.CliUserAgent, cts.Token);
        }
        catch
        {
            // Version check failed — show dialog without update info
        }

        var updateAvailable = latestVersion != null && ReleaseVersionChecker.CompareVersions(version, latestVersion) < 0;

        using var form = new Form
        {
            Text = "About ExcelMCP CLI",
            Size = new Size(420, updateAvailable ? 300 : 260),
            FormBorderStyle = FormBorderStyle.FixedDialog,
            StartPosition = FormStartPosition.CenterScreen,
            MaximizeBox = false,
            MinimizeBox = false,
            ShowInTaskbar = false,
            KeyPreview = true
        };

        // Allow Escape to close the dialog
        form.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Escape) form.Close();
        };

        var iconBox = new PictureBox
        {
            Image = SystemIcons.Information.ToBitmap(),
            SizeMode = PictureBoxSizeMode.AutoSize,
            Location = new Point(20, 20),
            AccessibleName = "ExcelMCP CLI icon",
            AccessibleRole = AccessibleRole.Graphic,
            TabStop = false
        };

        var nameLabel = new Label
        {
            Text = "ExcelMCP CLI Service",
            Font = new Font(Control.DefaultFont.FontFamily, 10, FontStyle.Bold),
            AutoSize = true,
            Location = new Point(70, 20),
            AccessibleName = "ExcelMCP CLI Service",
            AccessibleRole = AccessibleRole.StaticText
        };

        var versionLabel = new Label
        {
            Text = $"Version: {version}",
            AutoSize = true,
            Location = new Point(70, 45),
            AccessibleName = $"Version {version}",
            AccessibleRole = AccessibleRole.StaticText
        };

        var descLabel = new Label
        {
            Text = "Excel automation for coding agents.",
            AutoSize = true,
            Location = new Point(70, 75),
            AccessibleName = "Excel automation for coding agents",
            AccessibleRole = AccessibleRole.StaticText
        };

        const string githubUrl = DistributionInfo.RepositoryUrl;
        const string docsUrl = "https://excelmcpserver.dev/";

        var githubLabel = new Label
        {
            Text = "GitHub:",
            AutoSize = true,
            Location = new Point(70, 105),
            AccessibleRole = AccessibleRole.StaticText
        };
        var githubLink = new LinkLabel
        {
            Text = githubUrl,
            AutoSize = true,
            Location = new Point(125, 105),
            TabIndex = 0,
            AccessibleName = "GitHub repository link",
            AccessibleDescription = $"Opens {githubUrl} in browser"
        };
        githubLink.Click += (_, _) => OpenLink(githubUrl);

        var docsLabel = new Label
        {
            Text = "Docs:",
            AutoSize = true,
            Location = new Point(70, 130),
            AccessibleRole = AccessibleRole.StaticText
        };
        var docsLink = new LinkLabel
        {
            Text = docsUrl,
            AutoSize = true,
            Location = new Point(125, 130),
            TabIndex = 1,
            AccessibleName = "Documentation link",
            AccessibleDescription = $"Opens {docsUrl} in browser"
        };
        docsLink.Click += (_, _) => OpenLink(docsUrl);

        var tabIndex = 2;
        var buttonY = 165;
        form.Controls.AddRange([iconBox, nameLabel, versionLabel, descLabel, githubLabel, githubLink, docsLabel, docsLink]);

        if (updateAvailable)
        {
            var updateLabel = new Label
            {
                Text = $"Update available: {version} \u2192 {latestVersion}",
                ForeColor = SystemColors.HotTrack,
                Font = new Font(Control.DefaultFont, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(70, 160),
                AccessibleName = $"Update available from version {version} to {latestVersion}",
                AccessibleRole = AccessibleRole.StaticText
            };

            var updateCmd = new TextBox
            {
                Text = DistributionInfo.ReleasesUrl,
                ReadOnly = true,
                BorderStyle = BorderStyle.None,
                BackColor = form.BackColor,
                Location = new Point(70, 180),
                Size = new Size(320, 20),
                TabIndex = tabIndex++,
                AccessibleName = "Download URL, select to copy",
                AccessibleDescription = "Download the latest release from this URL"
            };

            form.Controls.AddRange([updateLabel, updateCmd]);
            buttonY = 210;
        }

        var okButton = new Button
        {
            Text = "&OK",
            DialogResult = System.Windows.Forms.DialogResult.OK,
            Size = new Size(80, 28),
            Location = new Point(160, buttonY),
            TabIndex = tabIndex,
            AccessibleName = "OK, close dialog"
        };
        form.AcceptButton = okButton;
        form.Controls.Add(okButton);

        form.ShowDialog();
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "Optional About-dialog browser navigation failure is traced, not allowed to terminate the daemon or alter any workbook operation.")]
    private static void OpenLink(string url)
    {
        try
        {
            using var process = System.Diagnostics.Process.Start(
                new System.Diagnostics.ProcessStartInfo(url) { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            System.Diagnostics.Trace.TraceWarning("Could not open the requested product link: {0}", ex.Message);
        }
    }


    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "The asynchronous tray exit boundary reports failed requested saves and leaves the controller running for the user's next decision.")]
    internal async Task ExitServiceAsync()
    {
        if (_exitPending || _disposed) return;
        _exitPending = true;
        var progress = _pendingClose ?? new TrayCloseProgress(_menuSessions);
        var stopped = false;
        try
        {
            // Interrupting a close must not authorize shutdown of a newly listed workbook.
            var owned = progress.OwnedSessions();
            var interrupted = _pendingClose is not null;
            var choice = interrupted || owned.Length == 0 ? DialogResult.No : _showPrompt(
                $"There are {owned.Length} sessions opened by ExcelMCP.\n\n{string.Join("\n", owned.Select(progress.Name))}\n\nSave and close before exiting?\n\n" +
                "Yes: save and close. No: close saved workbooks and leave unsaved ones open and visible.\n" +
                "Cancel keeps the service running. Attached workbooks will remain open.",
                "Exit ExcelMCP CLI", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (choice is not (DialogResult.Yes or DialogResult.No)) return;
            if (choice == DialogResult.Yes)
                await CloseSelectedAsync(owned, save: true, progress);
            VerifySelection(owned, interrupted || choice == DialogResult.Yes ? owned.Length : 0, progress);

            // The notification loop can stop before it displays a warning. Persist the
            // completed closes with the shutdown report, even during an ongoing Close All.
            var report = await Task.Run(() => _requestShutdown(progress));
            stopped = true;
            if (report is not null && !_disposed)
                _notify("Excel shutdown warning", report, ToolTipIcon.Warning);
        }
        catch (Exception ex)
        {
            if (!_disposed)
                _notify("Error", progress.WithNotice($"Service exit did not finish. {ex.Message}"), ToolTipIcon.Error);
        }
        finally
        {
            _exitPending = stopped;
        }
    }

    /// <summary>
    /// Hidden window that listens for the TaskbarCreated message broadcast by explorer.exe
    /// after it restarts, so the tray icon can be re-registered.
    /// </summary>
    private sealed class TaskbarNotificationWindow : NativeWindow
    {
        private readonly NotifyIcon _notifyIcon;
        private readonly uint _wmTaskbarCreated;

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern uint RegisterWindowMessage(string lpString);

        public TaskbarNotificationWindow(NotifyIcon notifyIcon)
        {
            _notifyIcon = notifyIcon;
            _wmTaskbarCreated = RegisterWindowMessage("TaskbarCreated");

            // Create a message-only window to receive broadcast messages
            CreateHandle(new CreateParams());
        }

        protected override void WndProc(ref Message m)
        {
            if (_wmTaskbarCreated != 0 && m.Msg == (int)_wmTaskbarCreated)
            {
                // Explorer restarted — re-register the tray icon
                _notifyIcon.Visible = false;
                _notifyIcon.Visible = true;
            }

            base.WndProc(ref m);
        }
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;

        _refreshTimer.Stop();
        _refreshTimer.Dispose();
        _taskbarWindow.DestroyHandle();
        _notifyIcon.Visible = false;
        _notifyIcon.Dispose();
        _contextMenu.Dispose();
    }
}
