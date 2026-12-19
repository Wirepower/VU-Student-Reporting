using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>
/// Main window for standalone VU Student Reporting V4 (4.0.0).
/// - Opens directly into Normal Teacher mode with NO login prompt and NO visible Login button.
/// - NO Settings button and NO Database Import buttons visible on the main page in Normal Teacher mode.
/// - Hidden login trigger: double-click the subtle version label (v4.0.0) in the bottom-right corner OR press Ctrl+Shift+L.
/// - While logged in: shows session status + Log out button in the bottom bar; Full Admin also gets the Settings button.
/// </summary>
internal sealed class MainShellForm : Form, IMessageFilter
{
    const int WmMouseWheel = 0x020A;

    /// <summary>19 Dec 2026: the mouse wheel scrolls the Student Reporting page up and down wherever the pointer is over it.</summary>
    public bool PreFilterMessage(ref Message m)
    {
        if (m.Msg != WmMouseWheel || _homePage is null || _homePage.IsDisposed || !ContainsFocus) return false;
        var delta = unchecked((short)((long)m.WParam >> 16));
        var lp = (long)m.LParam;
        var pt = new Point(unchecked((short)(lp & 0xFFFF)), unchecked((short)((lp >> 16) & 0xFFFF)));
        return _homePage.ScrollByWheel(delta, pt);
    }

    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        Application.AddMessageFilter(this);
    }

    protected override void OnHandleDestroyed(EventArgs e)
    {
        Application.RemoveMessageFilter(this);
        base.OnHandleDestroyed(e);
    }

    private V4SqlSettings _sqlSettings;
    private AccessSession _access = AccessSession.Normal;
    private AppSession _session = null!;
    private StudentReportingHost.StudentReportingPage? _homePage;
    private IReadOnlyList<AtsSigner> _cachedSigners = [];

    private readonly Panel _topBar = new()
    {
        Dock = DockStyle.Top,
        Height = 46,
        BackColor = UiTheme.Accent,
        Padding = new Padding(14, 6, 14, 6)
    };
    private readonly Label _titleLabel = new()
    {
        Text = "VU Student Reporting",
        ForeColor = Color.White,
        Font = new Font("Segoe UI", 12.5F, FontStyle.Bold),
        AutoSize = true,
        Dock = DockStyle.Left,
        TextAlign = ContentAlignment.MiddleLeft
    };
    private readonly Button _settingsBtn = new()
    {
        Text = "Settings",
        Dock = DockStyle.Right,
        Width = 96,
        FlatStyle = FlatStyle.Flat,
        BackColor = Color.White,
        ForeColor = UiTheme.Accent,
        Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
        Visible = false,
        Cursor = Cursors.Hand
    };
    /// <summary>19 Dec 2026: Check for Updates, same GitHub Releases check as V3.2. Always visible (teachers and admins).</summary>
    private readonly Button _updatesBtn = new()
    {
        Text = "Check for Updates",
        Dock = DockStyle.Right,
        Width = 140,
        FlatStyle = FlatStyle.Flat,
        BackColor = UiTheme.Accent,
        ForeColor = Color.White,
        Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
        Cursor = Cursors.Hand,
        Margin = new Padding(0)
    };
    private readonly Panel _contentHost = new()
    {
        Dock = DockStyle.Fill,
        BackColor = Color.White
    };
    private readonly Panel _bottomBar = new()
    {
        Dock = DockStyle.Bottom,
        Height = 28,
        BackColor = Color.FromArgb(245, 247, 250),
        Padding = new Padding(12, 3, 12, 3)
    };
    private readonly FlowLayoutPanel _sessionStrip = new()
    {
        Dock = DockStyle.Left,
        AutoSize = true,
        FlowDirection = FlowDirection.LeftToRight,
        WrapContents = false,
        Visible = false
    };
    private readonly Label _sessionLabel = new()
    {
        AutoSize = true,
        ForeColor = UiTheme.Accent,
        Font = new Font("Segoe UI", 8.75F, FontStyle.Bold),
        Padding = new Padding(0, 3, 8, 0)
    };
    private readonly LinkLabel _logoutLink = new()
    {
        Text = "Log out",
        AutoSize = true,
        LinkColor = Color.Firebrick,
        ActiveLinkColor = Color.DarkRed,
        Font = new Font("Segoe UI", 8.75F, FontStyle.Bold),
        Padding = new Padding(0, 3, 0, 0)
    };
    private readonly Label _versionLabel = new()
    {
        // 19 Dec 2026: creator credit beside the version. The whole label stays the hidden login trigger (double-click).
        Text = VersionCredit.LabelText(AppVersion.Number),
        Dock = DockStyle.Right,
        AutoSize = true,
        ForeColor = Color.FromArgb(150, 158, 168),
        Font = new Font("Segoe UI", 8.25F, FontStyle.Regular),
        TextAlign = ContentAlignment.MiddleRight,
        Padding = new Padding(8, 3, 2, 0)
    };

    public MainShellForm()
    {
        AppIcon.Apply(this);   // 19 Dec 2026: V4 app icon
        UiTheme.ApplyFormDefaults(this);
        Text = $"VU Student Reporting — v{AppVersion.Number}";
        MinimumSize = new Size(920, 620);
        ClientSize = new Size(1180, 760);
        StartPosition = FormStartPosition.CenterScreen;
        BackColor = Color.White;

        _settingsBtn.FlatAppearance.BorderSize = 0;
        _settingsBtn.Click += (_, _) => OpenSettings();

        _updatesBtn.FlatAppearance.BorderColor = Color.White;
        _updatesBtn.Click += async (_, _) =>
        {
            _updatesBtn.Enabled = false;
            try { await UpdateFlow.RunAsync(this, showNoUpdateMessage: true); }
            finally { if (!_updatesBtn.IsDisposed) _updatesBtn.Enabled = true; }
        };

        // Dock order: the last Right-docked control added sits furthest right, so add Settings first, then Check for Updates.
        _topBar.Controls.Add(_titleLabel);
        _topBar.Controls.Add(_settingsBtn);
        _topBar.Controls.Add(_updatesBtn);

        _logoutLink.LinkClicked += (_, _) => LogOut();
        _sessionStrip.Controls.Add(_sessionLabel);
        _sessionStrip.Controls.Add(_logoutLink);

        // Hidden login trigger: double-click the subtle version number in the bottom-right corner
        _versionLabel.DoubleClick += (_, _) => PromptHiddenLogin();

        _bottomBar.Controls.Add(_sessionStrip);
        _bottomBar.Controls.Add(_versionLabel);

        Controls.Add(_contentHost);
        Controls.Add(_topBar);
        Controls.Add(_bottomBar);

        _sqlSettings = V4SqlSettings.Load();
        RebuildSessionAndHome();
        ApplyAccessUi();

        Shown += (_, _) =>
        {
            UiTheme.FitToWorkingArea(this);
            _ = RefreshSignersCacheAsync();
            _ = UpdateFlow.RunStartupCheckAsync(this);   // 19 Dec 2026: silent startup check, as in V3.2
        };
    }

    /// <summary>Hidden login trigger: Ctrl+Shift+L opens the password dialog from anywhere in the window.</summary>
    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        if (keyData == (Keys.Control | Keys.Shift | Keys.L))
        {
            PromptHiddenLogin();
            return true;
        }
        return base.ProcessCmdKey(ref msg, keyData);
    }

    private void RebuildSessionAndHome()
    {
        var sqlStore = new SqlServerSiteStore(
            _sqlSettings,
            password: () => V4SqlSettings.LoadSqlPassword(),
            user: () => _access.IsLoggedIn ? _access.DisplayName : Environment.UserName);

        // V4 update (19 Dec 2026): the Teacher list is the Hub's Cert III teachers (dbo.HubItems, read only) merged with V4's own rows.
        var hubSettings = _sqlSettings;
        ISiteStore teacherStore = new HubTeachersSiteStore(sqlStore,
            async ct => HubTeachers.ParseAll(await HubTeachers.ReadJsonAsync(hubSettings, () => V4SqlSettings.LoadSqlPassword(), ct).ConfigureAwait(false)));

        var auth = new StudentReportingOwnLoginAuth(
            _access.IsLoggedIn ? _access.DisplayName : Environment.UserName);

        var options = new StudentReportingHostOptions
        {
            Store = teacherStore,
            Auth = auth,
            IsSample = false,
            SiteUrl = $"{_sqlSettings.Server}/{_sqlSettings.Database}",
            SqlServer = true,
            SharePointStorage = false,
            EmailDelivery = () => _session?.Install.EmailDelivery ?? EmailDeliveryOptions.Generate,
            CanUseOwnerScreens = () => _access.CanOpenSettings,
            IsStaff = () => _access.CanOpenSettings,
            OwnGroups = () => Array.Empty<string>(),
            // Strictly OFF on the main page — all database updates/imports live inside Full Admin Settings.
            CanImportReports = () => false,
            // Teachers can open Check Students Units to view unit ticks and profiling percentages.
            // Editability and Authority to Sit are controlled by AtsAuthority below.
            CanEditStudentUnits = () => true,
            AtsAuthority = () => _access.BuildAtsAuthority(_cachedSigners)
        };

        _session = AppSession.Start(options);

        _contentHost.SuspendLayout();
        _contentHost.Controls.Clear();
        _homePage?.Dispose();
        // V4 update (19 Dec 2026): Teacher Home sits inside the scrolling, fit-to-width Student Reporting page, so the window can be
        // resized and scrolled down to Notes and Submit (the bare panel was clipped, with no scroll bar).
        _homePage = (StudentReportingHost.StudentReportingPage)StudentReportingHost.Page(_session);
        _homePage.Dock = DockStyle.Fill;
        _contentHost.Controls.Add(_homePage);
        _contentHost.ResumeLayout(true);
    }

    private async Task RefreshSignersCacheAsync()
    {
        try
        {
            var rows = await _session.Store.GetItemsAsync(SharePointSchema.TeacherList).ConfigureAwait(true);
            // 19 Dec 2026: only teachers ticked Authorised Teacher in Settings > Teachers can sign Authority to Sit letters.
            var list = HubTeachers.AuthorisedSigners(rows);
            _cachedSigners = list;
        }
        catch
        {
            // Offline or SQL not yet reachable; keep existing cache.
        }
    }

    private void PromptHiddenLogin()
    {
        using var dlg = new V4LoginDialog(_session?.Store);
        if (dlg.ShowDialog(this) != DialogResult.OK || dlg.AuthenticatedSession is null)
            return;

        _access = dlg.AuthenticatedSession;
        ApplyAccessUi();
        _ = RefreshSignersCacheAsync();
    }

    private void LogOut()
    {
        _access = AccessSession.Normal;
        ApplyAccessUi();
    }

    private void ApplyAccessUi()
    {
        _settingsBtn.Visible = _access.CanOpenSettings;
        _sessionStrip.Visible = _access.ShowLogoutControl;
        _sessionLabel.Text = _access.StatusIndicator;
        _homePage?.RefreshEmailDeliveryIndicator();
    }

    private void OpenSettings()
    {
        if (!_access.CanOpenSettings) return;

        using var form = new SettingsForm(_session, _sqlSettings, updatedSql =>
        {
            _sqlSettings = updatedSql;
            RebuildSessionAndHome();
            ApplyAccessUi();
            _ = RefreshSignersCacheAsync();
        });
        form.ShowDialog(this);
        _homePage?.RefreshEmailDeliveryIndicator();
        _homePage?.RefreshStatus();
        _ = RefreshSignersCacheAsync();
    }
}
