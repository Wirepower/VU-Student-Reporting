using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

public sealed class SettingsForm : Form
{
    private readonly AppSession _session;
    private readonly TextBox _exemplarUrl = NewBox();
    private readonly TextBox _exemplarQual = NewBox();
    private readonly TextBox _exemplarToken = NewBox();
    private readonly TextBox _exemplarUser = NewBox();
    private readonly TextBox _exemplarPass = NewBox();
    private readonly Button _showPass = new() { Text = "Show", Width = 80, Height = 26 };
    private readonly Button _useDefault = new() { Text = "Use built-in default", AutoSize = true, Height = 28 };
    private readonly Button _testConnection = new() { Text = "Test connection", AutoSize = true, Height = 28 };
    private readonly Label _exemplarStatus = new() { AutoSize = true, MaximumSize = new Size(640, 0), ForeColor = Color.FromArgb(40, 40, 80) };
    private readonly Label _settingsPasswordState = new() { AutoSize = true, MaximumSize = new Size(640, 0), ForeColor = Color.FromArgb(80, 80, 80) };
    private readonly Label _ownerPasswordState = new() { AutoSize = true, MaximumSize = new Size(640, 0), ForeColor = Color.FromArgb(80, 80, 80) };
    private readonly TextBox _settingsPassword = NewBox();
    private readonly Button _showSettingsPassword = new() { Text = "Show", Width = 80, Height = 26 };
    private readonly Button _restoreSettingsPassword = new() { Text = "Restore default", AutoSize = true, Height = 28 };
    private readonly TextBox _ownerPassword = NewBox();
    private readonly Button _showOwnerPassword = new() { Text = "Show", Width = 80, Height = 26 };
    private readonly Button _restoreOwnerPassword = new() { Text = "Restore default", AutoSize = true, Height = 28 };
    private readonly TextBox _leaPath = NewBox();
    private readonly TextBox _leaFolder = NewBox();
    private AuthorityEmailsPanel? _authorityEmails;
    private ProfilingUnitsPanel? _profilingUnits;
    private QualificationsPanel? _qualifications;
    private EmailSettingsPanel? _emailSettings;
    private EmailTemplatesPanel? _emailTemplates;
    private readonly TextBox _swpLetThreshold = NewBox();
    private readonly TextBox _lepThreshold = NewBox();
    private readonly TextBox _dvMinimum = NewBox();
    private readonly TextBox _dvUnits = NewBox();
    private readonly Button _restoreLeaThresholds = new() { Text = "Restore UEE30820 defaults", AutoSize = true, Height = 28 };
    private bool _clearExemplarToDefault;
    private bool _loadingExemplar;
    private bool _restoreSettingsDefault;
    private bool _restoreOwnerDefault;
    private bool _loadingGatePasswords;

    private readonly bool _embedded;
    private readonly V4SqlSettings? _sqlSettings;
    private readonly Action<V4SqlSettings>? _onSqlSaved;

    internal SettingsForm(AppSession session, V4SqlSettings sqlSettings, Action<V4SqlSettings> onSqlSaved)
        : this(session, false, sqlSettings, onSqlSaved) { }

    /// <summary>4.0.0 standalone V4 Settings dialog (Full Admin only).</summary>
    internal SettingsForm(AppSession session, bool embedded = false, V4SqlSettings? sqlSettings = null, Action<V4SqlSettings>? onSqlSaved = null)
    {
        _session = session;
        _embedded = embedded;
        _sqlSettings = sqlSettings;
        _onSqlSaved = onSqlSaved;
        AppIcon.Apply(this);   // 19 Dec 2026: V4 app icon
        UiTheme.ApplyFormDefaults(this);
        Text = "Settings — VU Student Reporting V4";
        MinimumSize = new Size(640, 460);
        ClientSize = new Size(920, 680);
        AutoScaleMode = AutoScaleMode.None;
        AutoScroll = false;

        WireFieldEvents();

        var tabs = new TabControl
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            Padding = new Point(8, 4)
        };
        if (_sqlSettings is not null && _onSqlSaved is not null)
            tabs.TabPages.Add(SettingsLayout.Page("SQL Connection", new SqlConnectionPanel(_sqlSettings, _onSqlSaved)));
        AddLazyTab(tabs, "Passwords & Access", () => new PasswordsAccessPanel(_session));
        AddLazyTab(tabs, "Database Imports", () => new MonthlyImportsPanel(_session, "Database Imports"));

        tabs.TabPages.Add(SettingsLayout.Page(AccessSplit.GeneralSettings, SettingsLayout.ScrollHost(BuildGeneralPage())));
        AddLazyTab(tabs, AccessSplit.EmailSettings, () =>
        {
            _emailSettings = new EmailSettingsPanel(_session);
            _emailSettings.SignatureChanged += (_, _) =>
            {
                _emailTemplates?.RefreshSignaturePreview();
                _authorityEmails?.RefreshSignaturePreview();
            };
            return _emailSettings;
        });
        AddLazyTab(tabs, "Email Templates", () => _emailTemplates = new EmailTemplatesPanel(_session));
        AddLazyTab(tabs, "Profiling Units", () => _profilingUnits = new ProfilingUnitsPanel(_session));
        tabs.TabPages.Add(SettingsLayout.Page(AccessSplit.ThresholdsTab, SettingsLayout.ScrollHost(BuildThresholdsPage())));
        AddLazyTab(tabs, AccessSplit.AuthorityEmails, () => _authorityEmails = new AuthorityEmailsPanel(_session));
        AddLazyTab(tabs, AccessSplit.QualificationsTab, () => _qualifications = new QualificationsPanel(_session));
        AddLazyTab(tabs, "Teachers", () => new TeachersPanel(_session));
        AddLazyTab(tabs, AccessSplit.Branding, () => new BrandingPanel(_session));
        tabs.TabPages.Add(SettingsLayout.Page(AccessSplit.ExemplarTab, SettingsLayout.ScrollHost(BuildExemplarPage())));

        tabs.SelectedIndexChanged += (_, _) =>
        {
            EnsureTab(tabs.SelectedTab);
            if (_emailSettings is not null) _ = _emailSettings.RefreshPreviewAsync();
            _emailTemplates?.RefreshSignaturePreview();
            _authorityEmails?.RefreshSignaturePreview();
        };

        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            AutoSize = true,
            FlowDirection = FlowDirection.RightToLeft,
            Padding = new Padding(12, 8, 12, 8)
        };
        var cancel = UiTheme.SecondaryButton("Cancel");
        cancel.Width = 110;
        cancel.Click += (_, _) => { DialogResult = DialogResult.Cancel; Close(); };
        var save = UiTheme.PrimaryButton("Save");
        save.Width = 110;
        save.Click += (_, _) => SaveAndClose();
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(save);

        Controls.Add(tabs);
        Controls.Add(buttons);
        BackColor = SystemColors.GradientActiveCaption;
        if (_embedded)
        {
            TopLevel = false;
            FormBorderStyle = FormBorderStyle.None;
            Dock = DockStyle.Fill;
            BackColor = Color.White;
            cancel.Visible = false;
        }
        LoadValues();
        SettingsLayout.WrapToWidth(this);   // 14 Dec 2026 (fixes)
        Shown += (_, _) => UiTheme.FitToWorkingArea(this);
        Shown += (_, _) => TrainingHooks.Fire(TrainingHook.SrSettingsOpen);   // 3.0.0 item 14
    }

    private void WireFieldEvents()
    {
        _exemplarUser.TextChanged += (_, _) => { if (!_loadingExemplar) _clearExemplarToDefault = false; };
        _exemplarPass.TextChanged += (_, _) => { if (!_loadingExemplar) _clearExemplarToDefault = false; };
        _showPass.Click += (_, _) => TogglePasswordVisible();
        _useDefault.Click += (_, _) => UseBuiltInExemplarDefault();
        _testConnection.Click += async (_, _) => await TestExemplarConnectionAsync();
        _settingsPassword.UseSystemPasswordChar = true;
        _ownerPassword.UseSystemPasswordChar = true;
        _settingsPassword.TextChanged += (_, _) => { if (!_loadingGatePasswords) _restoreSettingsDefault = false; };
        _ownerPassword.TextChanged += (_, _) => { if (!_loadingGatePasswords) _restoreOwnerDefault = false; };
        _showSettingsPassword.Click += (_, _) => ToggleBox(_settingsPassword, _showSettingsPassword);
        _showOwnerPassword.Click += (_, _) => ToggleBox(_ownerPassword, _showOwnerPassword);
        _restoreSettingsPassword.Click += (_, _) => RestoreSettingsPassword();
        _restoreOwnerPassword.Click += (_, _) => RestoreOwnerPassword();
        _restoreLeaThresholds.Click += (_, _) => RestoreLeaThresholds();
        _exemplarToken.UseSystemPasswordChar = true;
        _exemplarPass.UseSystemPasswordChar = true;
    }

    private TableLayoutPanel BuildGeneralPage()
    {
        var layout = SettingsLayout.Fields();
        var row = 0;
        row = SettingsLayout.AddHeading(layout, row, "App options");
        // 4.0.0 (SR audit decision 2): shown only when the Hub stores its data in SharePoint. The saved value is kept either way.
        if (SrSettingsVisibility.ShowSharePointAtsFolder(_session.Host.SharePointStorage))
            row = SettingsLayout.AddRow(layout, row, "SharePoint folder for Authority to Sit letters", _leaFolder,
            "Created in SAR_LeaForms by Electrotechnology Hub Settings › Data connection › Check / set up SharePoint. Default: LEA Authorisation Forms. Reused if it already exists.");
        // 3.0.0 I: the folder letters save to (VU installs: the P: drive folder). Browse, and Use default folder when the installer set one.
        row = SettingsLayout.AddRow(layout, row, "Authority to Sit letters folder", LeaPathRow(),
            LeaPathHint);
        return layout;
    }

    public const string LeaPathHint = "Letters are saved here first, then copied to SharePoint or SQL Server. If this folder can't be reached in time (for example a network drive is disconnected) the letter is saved in the AppData folder instead, the message names both folders, and it is moved here automatically when the folder is back. Leave it blank for the default.";

    private Control LeaPathRow()
    {
        _leaPath.Width = 420;
        var browse = new Button { Text = "Browse…", AutoSize = true, Height = 28, Name = "LeaPathBrowse" };
        browse.Click += (_, _) =>
        {
            using var d = new FolderBrowserDialog { Description = "Choose the folder for Authority to Sit letters", UseDescriptionForTitle = true };
            if (Directory.Exists(_leaPath.Text)) d.SelectedPath = _leaPath.Text;
            if (d.ShowDialog(this) == DialogResult.OK) _leaPath.Text = d.SelectedPath;
        };
        var reset = new Button { Text = LeaOutputPaths.UsePresetLabel, AutoSize = true, Height = 28, Name = "LeaPathUsePreset", Visible = !string.IsNullOrWhiteSpace(LeaOutputPaths.PresetPath) };
        reset.Click += (_, _) => _leaPath.Text = LeaOutputPaths.PresetPath ?? "";
        // 5 Dec 2026 build: the path box stretches with the window and the two buttons always show in full (the box was a fixed 420 px
        // in a row that ran past the right edge, clipping Browse… and Use default folder).
        _leaPath.Width = 160; _leaPath.MinimumSize = new Size(160, 0); _leaPath.Dock = DockStyle.Fill; _leaPath.Margin = new Padding(0, 2, 6, 0);
        browse.Margin = new Padding(0, 0, 6, 0); reset.Margin = Padding.Empty;
        var row = new TableLayoutPanel { Name = "LeaPathRow", AutoSize = true, ColumnCount = 3, RowCount = 1, Margin = Padding.Empty, Padding = Padding.Empty };
        row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        row.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        row.Controls.Add(_leaPath, 0, 0); row.Controls.Add(browse, 1, 0); row.Controls.Add(reset, 2, 0);
        return row;
    }

    private TableLayoutPanel BuildExemplarPage()
    {
        var layout = SettingsLayout.Fields();
        var row = 0;
        row = SettingsLayout.AddHeading(layout, row, "Exemplar profiling");
        row = SettingsLayout.AddRow(layout, row, "Exemplar API base URL", _exemplarUrl,
            "Default is the production API. Leave this unless you are pointed at staging.");
        row = SettingsLayout.AddRow(layout, row, "Exemplar qualification ID", _exemplarQual,
            "Optional. If empty, the app tries the two built-in qualification IDs.");
        row = SettingsLayout.AddRow(layout, row, "Exemplar API token", _exemplarToken,
            "Optional. Leave empty to use the JAR login. The session token stays on this computer. The username and password override is stored on SharePoint when connected.");
        row = SettingsLayout.AddRow(layout, row, "Exemplar API username", _exemplarUser,
            "Prefills the current login (saved override or built-in default). Shown in plain text.");
        var passRow = PasswordRow(_exemplarPass, _showPass);
        row = SettingsLayout.AddRow(layout, row, "Exemplar API password", passRow,
            "Prefills the current login. Masked until you press Show.");
        row = SettingsLayout.AddFull(layout, row, _useDefault);
        row = SettingsLayout.AddFull(layout, row, new Label
        {
            Text = "Use built-in default clears a saved override. Environment variables, if set, still take priority when signing in.",
            AutoSize = true, ForeColor = Color.FromArgb(80, 80, 80), MaximumSize = new Size(560, 0)
        });
        row = SettingsLayout.AddFull(layout, row, _testConnection);
        row = SettingsLayout.AddFull(layout, row, _exemplarStatus);
        return layout;
    }

    private TableLayoutPanel BuildPasswordsPage()
    {
        var layout = SettingsLayout.Fields();
        var row = 0;
        row = SettingsLayout.AddHeading(layout, row, "Admin passwords");
        row = SettingsLayout.AddRow(layout, row, "Settings password", PasswordRow(_settingsPassword, _showSettingsPassword),
            "Opens this Settings screen (all tabs, including Check / Set up, imports, and templates). Masked until Show. Changing a unit tick also accepts this password.");
        row = SettingsLayout.AddFull(layout, row, _restoreSettingsPassword);
        row = SettingsLayout.AddRow(layout, row, "Owner / Admin password", PasswordRow(_ownerPassword, _showOwnerPassword),
            "Opens only the Admin monthly-imports screen. It cannot change settings. The two passwords must be different.");
        row = SettingsLayout.AddFull(layout, row, _restoreOwnerPassword);
        row = SettingsLayout.AddFull(layout, row, new Label
        {
            Text = "Restore default clears a saved override so the built-in password is used again. When this computer is connected to SharePoint, the override is stored on the site (encrypted) and is the same on every computer. Environment variables, if set, still take priority for Exemplar.",
            AutoSize = true, ForeColor = Color.FromArgb(80, 80, 80), MaximumSize = new Size(560, 0)
        });
        row = SettingsLayout.AddFull(layout, row, _settingsPasswordState);
        row = SettingsLayout.AddFull(layout, row, _ownerPasswordState);
        return layout;
    }

    private TableLayoutPanel BuildThresholdsPage()
    {
        var layout = SettingsLayout.Fields();
        var row = 0;
        row = SettingsLayout.AddHeading(layout, row, "LEA/Profiling Thresholds");
        row = SettingsLayout.AddRow(layout, row, "LEA (SWP/LET) average threshold %", _swpLetThreshold,
            "Used when the SWP/LET trigger unit is ticked (UEEEL0012 for UEE30820; set per qualification on the Qualifications tab). Below this, Student Units hides the LEA section. UEE30820 default: 85.");
        row = SettingsLayout.AddRow(layout, row, "Licensed (LEP) average threshold %", _lepThreshold,
            "Used when the LEP trigger unit is ticked (UEEEL0039 for UEE30820). UEE30820 default: 100.");
        row = SettingsLayout.AddRow(layout, row, "DV minimum EXP/DEMO %", _dvMinimum,
            "Each DV unit must have Experience and Demonstration at or above this (N/A fails). UEE30820 default: 50.");
        row = SettingsLayout.AddRow(layout, row, "DV units excluded from the average", _dvUnits,
            "Comma-separated unit codes. UEE30820 default: UEEDV0005, UEEDV0008. Used by UEE30820, and by any qualification that ticks 'Use the DV units on the LEA/Profiling Thresholds tab'.");
        row = SettingsLayout.AddFull(layout, row, _restoreLeaThresholds);
        return layout;
    }

    private void TogglePasswordVisible()
    {
        var show = _exemplarPass.UseSystemPasswordChar;
        _exemplarPass.UseSystemPasswordChar = !show;
        _showPass.Text = show ? "Hide" : "Show";
    }

    private void UseBuiltInExemplarDefault()
    {
        // EHA-63: the generic installer has no built-in login, so nothing is cleared and the boxes are kept.
        if (!ExemplarCredentialSource.HasEmbeddedDefault)
        {
            MessageBox.Show(this, "This installation has no built-in Exemplar login. Enter the username and password, then save.", "Exemplar login", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        _loadingExemplar = true;
        try
        {
            var (user, password) = ExemplarCredentialSource.ForSettingsDisplay(null, null);
            _exemplarUser.Text = user ?? "";
            _exemplarPass.Text = password ?? "";
            _exemplarPass.UseSystemPasswordChar = true;
            _showPass.Text = "Show";
            _clearExemplarToDefault = true;
        }
        finally { _loadingExemplar = false; }
    }

    private void LoadValues()
    {
        var s = _session.Settings;
        _exemplarUrl.Text = string.IsNullOrWhiteSpace(s.ExemplarApiBaseUrl) ? ExemplarProfilingClient.DefaultBaseUrl : s.ExemplarApiBaseUrl;
        _exemplarQual.Text = s.ExemplarQualificationId;
        _exemplarToken.Text = s.ExemplarApiToken ?? "";
        _loadingExemplar = true;
        try
        {
            var (user, password) = ExemplarCredentialSource.ForSettingsDisplay(s.ExemplarApiUsername, s.ExemplarApiPassword);
            _exemplarUser.Text = user ?? "";
            _exemplarPass.Text = password ?? "";
            _exemplarPass.UseSystemPasswordChar = true;
            _showPass.Text = "Show";
            _clearExemplarToDefault = false;
        }
        finally { _loadingExemplar = false; }
        _leaFolder.Text = LeaFolderNames.Sanitize(s.LeaSharePointFolder);
        _leaPath.Text = LeaFolderNames.LocalFallbackDirectory(s.LeaOutputPath);
        ApplyThresholdsToFields(LeaThresholds.V32Defaults);
        _ = LoadThresholdsAsync();
        LoadGatePasswords(s);
        RefreshExemplarStatus();
    }

    private void LoadGatePasswords(AppSettings s)
    {
        _loadingGatePasswords = true;
        try
        {
            _settingsPassword.Text = PasswordGate.CurrentSettingsPassword(s.SettingsPassword);
            _ownerPassword.Text = PasswordGate.CurrentOwnerPassword(s.OwnerPassword) ?? "";
            _settingsPassword.UseSystemPasswordChar = true;
            _ownerPassword.UseSystemPasswordChar = true;
            _showSettingsPassword.Text = "Show";
            _showOwnerPassword.Text = "Show";
            _restoreSettingsDefault = false;
            _restoreOwnerDefault = false;
        }
        finally { _loadingGatePasswords = false; }
        RefreshPasswordDiagnostics();
    }

    private async Task LoadThresholdsAsync()
    {
        try
        {
            var thresholds = await LeaThresholdStore.LoadAsync(_session.Store);
            if (IsDisposed) return;
            BeginInvoke(() =>
            {
                if (!IsDisposed) ApplyThresholdsToFields(thresholds);
            });
        }
        catch
        {
            if (!IsDisposed)
                BeginInvoke(() => { if (!IsDisposed) ApplyThresholdsToFields(LeaThresholds.V32Defaults); });
        }
    }

    private void ApplyThresholdsToFields(LeaThresholds thresholds)
    {
        _swpLetThreshold.Text = LeaThresholds.FormatPercentNumber(thresholds.SwpLetAverageThreshold);
        _lepThreshold.Text = LeaThresholds.FormatPercentNumber(thresholds.LepAverageThreshold);
        _dvMinimum.Text = LeaThresholds.FormatPercentNumber(thresholds.DvMinimumPercent);
        _dvUnits.Text = thresholds.DvUnitCodesText;
    }

    private void RestoreLeaThresholds() => ApplyThresholdsToFields(LeaThresholds.V32Defaults);

    private bool TryReadThresholds(out LeaThresholds thresholds, out string? error)
    {
        thresholds = LeaThresholds.V32Defaults;
        error = null;
        if (!LeaThresholdStore.TryParsePercent(_swpLetThreshold.Text, out var swp))
        {
            error = "Enter the LEA (SWP/LET) average threshold as a number between 0 and 100.";
            return false;
        }
        if (!LeaThresholdStore.TryParsePercent(_lepThreshold.Text, out var lep))
        {
            error = "Enter the Licensed (LEP) average threshold as a number between 0 and 100.";
            return false;
        }
        if (!LeaThresholdStore.TryParsePercent(_dvMinimum.Text, out var dvMin))
        {
            error = "Enter the DV minimum EXP/DEMO percentage as a number between 0 and 100.";
            return false;
        }
        var codes = LeaThresholds.ParseUnitCodes(_dvUnits.Text);
        if (codes.Count == 0)
        {
            error = "Enter at least one DV unit code, or press Restore UEE30820 defaults.";
            return false;
        }
        thresholds = new LeaThresholds
        {
            SwpLetAverageThreshold = swp,
            LepAverageThreshold = lep,
            DvMinimumPercent = dvMin,
            DvUnitCodes = codes
        };
        return true;
    }

    private async void SaveAndClose()
    {
        var s = _session.Settings;
        if (!TryApplyGatePasswords(s))
            return;
        if (!TryReadThresholds(out var thresholds, out var thresholdError))
        {
            MessageBox.Show(this, thresholdError, "Settings", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        var qualificationError = _qualifications?.ValidateAll();
        if (qualificationError is not null)
        {
            MessageBox.Show(this, "Qualifications: " + qualificationError, "Settings", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        s.ExemplarApiBaseUrl = string.IsNullOrWhiteSpace(_exemplarUrl.Text)
            ? ExemplarProfilingClient.DefaultBaseUrl
            : _exemplarUrl.Text.Trim();
        s.ExemplarQualificationId = _exemplarQual.Text.Trim();
        s.ExemplarApiToken = string.IsNullOrWhiteSpace(_exemplarToken.Text) ? null : _exemplarToken.Text;
        ApplyExemplarLoginSave(s);
        s.LeaSharePointFolder = LeaFolderNames.Sanitize(_leaFolder.Text);
        _leaFolder.Text = s.LeaSharePointFolder;
        s.LeaOutputPath = _leaPath.Text.Trim();   // 3.0.0 I: saved as typed (blank = the default folder)
        // 3.0.0 I and AQ: letters waiting in AppData now go to the new folder.
        try { if (!s.OfflineTestMode) new LeaMoveQueue().Retarget(LeaOutputPaths.ConfiguredOrDefault(s.LeaOutputPath)); } catch (Exception ex) { LeaLog.Write("LEA move queue could not be updated: " + ex.GetType().Name); }

        _session.SaveSettings();
        try
        {
            await LeaThresholdStore.SaveAsync(_session.Store, thresholds);
            if (_emailSettings is not null)
                await _emailSettings.SaveAsync();
            if (_authorityEmails is not null)
                await _authorityEmails.SaveAsync();
            if (_qualifications is not null)
                await _qualifications.SaveAsync();
            if (_profilingUnits is not null)
                await _profilingUnits.SaveAsync();
            try
            {
                var items = await _session.Store.GetItemsAsync(SharePointSchema.Settings);
                if (items.Count > 0 && items[0].TryGetValue("ID", out var id) && id is not null)
                {
                    await _session.Store.UpdateItemFieldsAsync(SharePointSchema.Settings, id, new Dictionary<string, object?>
                    {
                        [LeaFolderNames.SettingsField] = s.LeaSharePointFolder
                    });
                }
            }
            catch
            {
                // Column may be missing on an older list; the folder name is still in local settings.
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "The other settings were saved, but the LEA thresholds or Authority email templates could not be written: " + LeaLog.Sanitize(ex.Message),
                "Settings", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        // 7.0.0: no Student Reporting setting is connection-level (the connection is the Timetable's), so nothing reconnects.
        MessageBox.Show(this, "Settings saved", "Settings", MessageBoxButtons.OK, MessageBoxIcon.Information);
        if (_embedded) return;
        DialogResult = DialogResult.OK;
        Close();
    }

    private void ApplyExemplarLoginSave(AppSettings s)
    {
        var user = _exemplarUser.Text.Trim();
        var password = _exemplarPass.Text;
        if (!ExemplarCredentialSource.ShouldPersistAsOverride(user, password, _clearExemplarToDefault))
        {
            s.ExemplarApiUsername = null;
            s.ExemplarApiPassword = null;
            return;
        }
        s.ExemplarApiUsername = user;
        s.ExemplarApiPassword = password;
    }

    /// <summary>4.0.0: the Settings and Owner/Admin passwords are no longer used or shown, so saving leaves any stored value as it was.</summary>
    private bool TryApplyGatePasswords(AppSettings s) => true;

    private bool TryApplyGatePasswordsRetired(AppSettings s)
    {
        var settingsPassword = _settingsPassword.Text;
        var ownerPassword = _ownerPassword.Text;
        if (string.IsNullOrEmpty(settingsPassword) || string.IsNullOrEmpty(ownerPassword))
        {
            MessageBox.Show("Enter both the Settings password and the Owner / Admin password, or use Restore default.", "Settings", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }
        if (PasswordGate.SamePassword(settingsPassword, ownerPassword))
        {
            MessageBox.Show("The Settings password and the Owner / Admin password must be different.", "Settings", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }

        s.SettingsPassword = PasswordGate.ShouldPersist(settingsPassword, PasswordGate.DefaultSettingsPassword, _restoreSettingsDefault)
            ? settingsPassword
            : null;
        s.OwnerPassword = PasswordGate.ShouldPersist(ownerPassword, PasswordGate.EmbeddedOwnerDefault(), _restoreOwnerDefault)
            ? ownerPassword
            : null;
        return true;
    }

    private static void ToggleBox(TextBox box, Button toggle)
    {
        var show = box.UseSystemPasswordChar;
        box.UseSystemPasswordChar = !show;
        toggle.Text = show ? "Hide" : "Show";
    }

    private void RestoreSettingsPassword()
    {
        _loadingGatePasswords = true;
        try
        {
            _settingsPassword.Text = PasswordGate.DefaultSettingsPassword;
            _settingsPassword.UseSystemPasswordChar = true;
            _showSettingsPassword.Text = "Show";
            _restoreSettingsDefault = true;
        }
        finally { _loadingGatePasswords = false; }
        RefreshExemplarStatus();
        RefreshPasswordDiagnostics();
    }

    private void RestoreOwnerPassword()
    {
        _loadingGatePasswords = true;
        try
        {
            _ownerPassword.Text = PasswordGate.CurrentOwnerPassword(null) ?? "";
            _ownerPassword.UseSystemPasswordChar = true;
            _showOwnerPassword.Text = "Show";
            _restoreOwnerDefault = true;
        }
        finally { _loadingGatePasswords = false; }
        RefreshExemplarStatus();
        RefreshPasswordDiagnostics();
    }



    private void RefreshPasswordDiagnostics()
    {
        var s = _session.Settings;
        _settingsPasswordState.Text = "A custom Settings password is saved: " +
            (PasswordGate.HasCustomSettingsPassword(s.SettingsPassword) ? "yes" : "no");
        _ownerPasswordState.Text = "A custom Owner / Admin password is saved: " +
            (PasswordGate.HasCustomOwnerPassword(s.OwnerPassword) ? "yes" : "no");
    }

    private void RefreshExemplarStatus()
    {
        _exemplarStatus.Text = string.IsNullOrWhiteSpace(_session.Settings.ExemplarApiToken) &&
            string.IsNullOrWhiteSpace(_session.Settings.ExemplarApiUsername) &&
            !ExemplarCredentialSource.HasEmbeddedDefault
            ? "Not configured"
            : "Ready";
    }

    private async Task TestExemplarConnectionAsync()
    {
        var client = ExemplarSession.Get(_session.Settings);
        _exemplarStatus.Text = "Testing…";
        _exemplarStatus.Text = await Task.Run(() => client.TestConnection());
    }

    private static TableLayoutPanel PasswordRow(TextBox box, Button toggle)
    {
        var row = new TableLayoutPanel { ColumnCount = 2, AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0, 4, 0, 4) };
        row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        box.Anchor = AnchorStyles.Left | AnchorStyles.Right;
        box.Margin = new Padding(0, 0, 8, 0);
        row.Controls.Add(box, 0, 0);
        row.Controls.Add(toggle, 1, 0);
        return row;
    }

    private static TextBox NewBox() => new()
    {
        BorderStyle = BorderStyle.FixedSingle,
        Height = 26,
        Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top,
        Dock = DockStyle.Fill
    };

    /// <summary>14 Dec 2026 (fixes): inside the Hub this form is a child window; it keeps the size the Hub gives it (HostedFormSize).</summary>
    protected override void SetBoundsCore(int x, int y, int width, int height, BoundsSpecified specified)
    {
        base.SetBoundsCore(x, y, width, height, specified);
        HostedFormSize.AfterSetBounds(this, width, height, specified);
    }

    protected override void WndProc(ref Message m)
    {
        base.WndProc(ref m);
        HostedFormSize.AfterWndProc(this, ref m);
    }

    private static void AddLazyTab(TabControl tabs, string title, Func<Control> build)
    {
        var page = new TabPage(title) { Padding = Padding.Empty };
        page.Tag = build;
        tabs.TabPages.Add(page);
    }

    private static void EnsureTab(TabPage? page)
    {
        if (page?.Tag is not Func<Control> build) return;
        var content = build();
        SettingsLayout.WrapToWidth(content);   // 14 Dec 2026 (fixes): notes wrap at the tab's width, not a fixed 560 to 720
        // 3.0.0 item 9: every tab scrolls when its content is taller than the window (the lazy tabs had no scroll bar).
        page.Controls.Add(SettingsLayout.FillScrollHost(content));
        page.Tag = content;
    }
}
