using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>
/// Settings › SQL Connection tab (Full Admin only).
/// Configures connection to ElectrotechnologyHUB on SQL Server and blocks ElectrotechnologyReports (V3.2).
/// </summary>
internal sealed class SqlConnectionPanel : UserControl
{
    private readonly Action<V4SqlSettings> _onSaved;
    private readonly TextBox _server = new() { Width = 360, BorderStyle = BorderStyle.FixedSingle };
    private readonly NumericUpDown _port = new() { Minimum = 0, Maximum = 65535, Value = V4SqlSettings.DefaultPort, Width = 100 };
    private readonly TextBox _database = new() { Width = 360, BorderStyle = BorderStyle.FixedSingle };
    private readonly RadioButton _authWindows = new() { Text = "Windows Authentication (recommended — uses VU domain login)", AutoSize = true, Checked = true };
    private readonly RadioButton _authSql = new() { Text = "SQL Server Login (username and DPAPI-protected password)", AutoSize = true };
    private readonly TextBox _userName = new() { Width = 280, BorderStyle = BorderStyle.FixedSingle };
    private readonly TextBox _password = new() { Width = 280, BorderStyle = BorderStyle.FixedSingle, UseSystemPasswordChar = true };
    private readonly CheckBox _encrypt = new() { Text = "Encrypt connection", AutoSize = true, Checked = true };
    private readonly CheckBox _trustCert = new() { Text = "Trust server certificate", AutoSize = true, Checked = true };
    private readonly CheckBox _usesVpn = new() { Text = "Server requires VU VPN when off-campus", AutoSize = true, Checked = true };
    private readonly Button _testBtn = UiTheme.SecondaryButton("Test connection");
    private readonly Button _setupBtn = UiTheme.SecondaryButton("Create missing SR tables");
    private readonly Button _saveBtn = UiTheme.PrimaryButton("Save SQL connection");
    private readonly Label _status = new() { AutoSize = true, MaximumSize = new Size(680, 0), Padding = new Padding(0, 6, 0, 6) };

    // 19 Dec 2026: Setup Backup & New Database
    private readonly Button _backupSetupBtn = UiTheme.SecondaryButton("Backup Setup...");
    private readonly Button _restoreSetupBtn = UiTheme.SecondaryButton("Restore Setup...");
    private readonly Button _copySetupBtn = UiTheme.SecondaryButton("Copy Setup from Hub DB...");

    public SqlConnectionPanel(V4SqlSettings current, Action<V4SqlSettings> onSaved)
    {
        _onSaved = onSaved;
        Dock = DockStyle.Fill;
        AutoScroll = true;
        BackColor = Color.White;
        Padding = new Padding(16);

        var layout = SettingsLayout.Fields();
        var row = 0;

        row = SettingsLayout.AddHeading(layout, row, "SQL Server connection (ElectrotechnologyHUB)");
        row = SettingsLayout.AddRow(layout, row, "SQL Server", _server,
            $"Default: {V4SqlSettings.DefaultServer}. Settings are stored locally in %LOCALAPPDATA%\\{AppPaths.FolderName}\\.");
        row = SettingsLayout.AddRow(layout, row, "Port", _port,
            "Default: 1433. Set to 0 only for a named instance.");
        row = SettingsLayout.AddRow(layout, row, "Database", _database,
            $"Default: {V4SqlSettings.DefaultDatabase} (shared with Electrotechnology Hub). '{V4SqlSettings.BlockedV32Database}' (live V3.2) is blocked.");

        var authPanel = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.TopDown, WrapContents = false, Margin = Padding.Empty };
        authPanel.Controls.Add(_authWindows);
        authPanel.Controls.Add(_authSql);
        row = SettingsLayout.AddRow(layout, row, "Authentication", authPanel);

        row = SettingsLayout.AddRow(layout, row, "SQL Username", _userName, "Used only when SQL Server Login is selected.");
        row = SettingsLayout.AddRow(layout, row, "SQL Password", _password, "Encrypted per Windows user with DPAPI (never stored in plain text).");

        var opts = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.TopDown, WrapContents = false, Margin = Padding.Empty };
        opts.Controls.Add(_encrypt);
        opts.Controls.Add(_trustCert);
        opts.Controls.Add(_usesVpn);
        row = SettingsLayout.AddRow(layout, row, "Connection options", opts);

        var buttons = new FlowLayoutPanel { AutoSize = true, WrapContents = true, Padding = new Padding(0, 8, 0, 4) };
        _testBtn.AutoSize = true;
        _setupBtn.AutoSize = true;
        _saveBtn.AutoSize = true;
        buttons.Controls.Add(_testBtn);
        buttons.Controls.Add(_setupBtn);
        buttons.Controls.Add(_saveBtn);
        row = SettingsLayout.AddRow(layout, row, "", buttons);
        row = SettingsLayout.AddRow(layout, row, "Status", _status);

        // 19 Dec 2026 (Frank): Backup Setup / Restore Setup / Copy Setup from Hub DB for setting up a new database.
        row = SettingsLayout.AddHeading(layout, row, "Setup Backup & New Database");
        var setupButtons = new FlowLayoutPanel { AutoSize = true, WrapContents = true, Padding = new Padding(0, 4, 0, 2), Margin = Padding.Empty };
        foreach (var b in new[] { _backupSetupBtn, _restoreSetupBtn, _copySetupBtn }) { b.AutoSize = true; setupButtons.Controls.Add(b); }
        row = SettingsLayout.AddRow(layout, row, "", setupButtons,
            "Includes settings, templates, qualifications, passwords, and teachers (no student records). " +
            "Backup Setup saves the setup of the database shown above to a .json file. Restore Setup loads a backup file into it " +
            "(creating missing SR tables first). Copy Setup from Hub DB copies the setup straight from another database on the same SQL Server " +
            "(default ElectrotechnologyHUB, read only).");
        _backupSetupBtn.Click += async (_, _) => await BackupSetupAsync();
        _restoreSetupBtn.Click += async (_, _) => await RestoreSetupAsync();
        _copySetupBtn.Click += async (_, _) => await CopySetupAsync();

        Controls.Add(layout);

        _authWindows.CheckedChanged += (_, _) => UpdateAuthFields();
        _authSql.CheckedChanged += (_, _) => UpdateAuthFields();
        _testBtn.Click += async (_, _) => await TestAsync();
        _setupBtn.Click += async (_, _) => await EnsureTablesAsync();
        _saveBtn.Click += (_, _) => Save();

        LoadSettings(current);
    }

    private void LoadSettings(V4SqlSettings s)
    {
        _server.Text = string.IsNullOrWhiteSpace(s.Server) ? V4SqlSettings.DefaultServer : s.Server;
        _port.Value = Math.Clamp(s.Port, 0, 65535);
        _database.Text = string.IsNullOrWhiteSpace(s.Database) ? V4SqlSettings.DefaultDatabase : s.Database;
        _authWindows.Checked = s.Authentication == SqlAuthMode.Windows;
        _authSql.Checked = s.Authentication == SqlAuthMode.SqlLogin;
        _userName.Text = s.UserName ?? "";
        _password.Text = V4SqlSettings.LoadSqlPassword() ?? "";
        _encrypt.Checked = s.Encrypt;
        _trustCert.Checked = s.TrustServerCertificate;
        _usesVpn.Checked = s.UsesVpn;
        UpdateAuthFields();
    }

    private void UpdateAuthFields()
    {
        var sqlLogin = _authSql.Checked;
        _userName.Enabled = sqlLogin;
        _password.Enabled = sqlLogin;
    }

    private V4SqlSettings ReadFromUi() => new()
    {
        Server = _server.Text.Trim(),
        Port = (int)_port.Value,
        Database = _database.Text.Trim(),
        Authentication = _authSql.Checked ? SqlAuthMode.SqlLogin : SqlAuthMode.Windows,
        UserName = _userName.Text.Trim(),
        Encrypt = _encrypt.Checked,
        TrustServerCertificate = _trustCert.Checked,
        UsesVpn = _usesVpn.Checked
    };

    private async Task TestAsync()
    {
        var s = ReadFromUi();
        var err = s.Validate();
        if (err is not null)
        {
            SetStatus(err, false);
            return;
        }

        SetBusy(true, "Testing SQL Server connection…");
        try
        {
            var pw = s.Authentication == SqlAuthMode.SqlLogin ? _password.Text : null;
            var res = await SrSqlDiagnostics.TestConnectionAsync(s, pw).ConfigureAwait(true);
            SetStatus(res.Message, res.Ok);
        }
        finally
        {
            SetBusy(false);
        }
    }

    private async Task EnsureTablesAsync()
    {
        var s = ReadFromUi();
        var err = s.Validate();
        if (err is not null)
        {
            SetStatus(err, false);
            return;
        }

        var confirm = MessageBox.Show(this,
            $"Check and create any missing Student Reporting tables (SrLists, SrItems, SrFolders, SrFiles) in '{s.Database}' on '{s.Server}'? Existing tables and data are never modified.",
            "Create missing SR tables", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
        if (confirm != DialogResult.Yes) return;

        SetBusy(true, "Checking / creating Student Reporting tables…");
        try
        {
            var pw = s.Authentication == SqlAuthMode.SqlLogin ? _password.Text : null;
            var msg = await SrSqlDiagnostics.EnsureStudentReportingTablesAsync(s, pw).ConfigureAwait(true);
            SetStatus(msg, true);
        }
        catch (Exception ex)
        {
            SetStatus(LeaLog.Sanitize(ex.Message), false);
        }
        finally
        {
            SetBusy(false);
        }
    }

    private void Save()
    {
        var s = ReadFromUi();
        var err = s.Validate();
        if (err is not null)
        {
            SetStatus(err, false);
            MessageBox.Show(this, err, "SQL Connection", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        try
        {
            s.Save();
            V4SqlSettings.SaveSqlPassword(s.Authentication == SqlAuthMode.SqlLogin ? _password.Text : null);
            _onSaved(s);
            SetStatus($"Saved SQL connection to {s.Server} / {s.Database}.", true);
        }
        catch (Exception ex)
        {
            SetStatus("Could not save settings: " + LeaLog.Sanitize(ex.Message), false);
        }
    }

    private void SetBusy(bool busy, string? status = null)
    {
        _testBtn.Enabled = !busy;
        _setupBtn.Enabled = !busy;
        _saveBtn.Enabled = !busy;
        _backupSetupBtn.Enabled = !busy;
        _restoreSetupBtn.Enabled = !busy;
        _copySetupBtn.Enabled = !busy;
        if (status is not null)
        {
            _status.ForeColor = Color.DimGray;
            _status.Text = status;
        }
    }

    private void SetStatus(string text, bool ok)
    {
        _status.ForeColor = ok ? Color.ForestGreen : Color.Firebrick;
        _status.Text = text;
    }

    // ---------------- 19 Dec 2026: Setup Backup & New Database ----------------

    private (V4SqlSettings Settings, string? Password)? ValidSettings(string title)
    {
        var s = ReadFromUi();
        var err = s.Validate();
        if (err is not null)
        {
            SetStatus(err, false);
            MessageBox.Show(this, err, title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return null;
        }
        return (s, s.Authentication == SqlAuthMode.SqlLogin ? _password.Text : null);
    }

    private async Task BackupSetupAsync()
    {
        const string title = "Backup Setup";
        if (ValidSettings(title) is not { } v) return;
        using var dlg = new SaveFileDialog
        {
            Title = "Save setup backup",
            Filter = "Setup backup (*.json)|*.json|All files (*.*)|*.*",
            DefaultExt = "json",
            FileName = V4SetupBackupService.DefaultBackupFileName(),
            OverwritePrompt = true,
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        SetBusy(true, $"Backing up setup from {v.Settings.Database}…");
        try
        {
            var res = await V4SetupBackupService.ExportFromSqlAsync(v.Settings, v.Password).ConfigureAwait(true);
            await File.WriteAllTextAsync(dlg.FileName, res.Json).ConfigureAwait(true);
            var msg = res.Summary(v.Settings.Database) + "\n\nSaved to:\n" + dlg.FileName;
            SetStatus(res.Summary(v.Settings.Database), true);
            MessageBox.Show(this, msg, title, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            SetStatus("Backup failed: " + LeaLog.Sanitize(ex.Message), false);
            MessageBox.Show(this, "Backup failed: " + LeaLog.Sanitize(ex.Message), title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally { SetBusy(false); }
    }

    private async Task RestoreSetupAsync()
    {
        const string title = "Restore Setup";
        if (ValidSettings(title) is not { } v) return;
        using var dlg = new OpenFileDialog
        {
            Title = "Open setup backup",
            Filter = "Setup backup (*.json)|*.json|All files (*.*)|*.*",
            CheckFileExists = true,
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        string json;
        SetupBackupDocument doc;
        try
        {
            json = await File.ReadAllTextAsync(dlg.FileName).ConfigureAwait(true);
            doc = V4SetupBackupService.Parse(json);
        }
        catch (Exception ex)
        {
            SetStatus("Restore failed: " + LeaLog.Sanitize(ex.Message), false);
            MessageBox.Show(this, LeaLog.Sanitize(ex.Message), title, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }
        var warn = $"Restore the setup from this backup into '{v.Settings.Database}' on '{v.Settings.Server}'?\n\n" +
                   $"Backup made: {(doc.ExportedUtc.Length > 0 ? doc.ExportedUtc : "unknown")} (from {(doc.SourceDatabase.Length > 0 ? doc.SourceDatabase : "unknown")})\n" +
                   $"Setup lists in the file: {string.Join(", ", doc.Lists.Select(l => l.Name))}\n\n" +
                   "The current settings, templates, qualifications, passwords and teachers in these lists will be OVERWRITTEN. " +
                   "Student records are not changed. Missing SR tables are created first.";
        if (doc.RejectedLists.Count > 0) warn += $"\n\nLists in the file that are not setup lists will be skipped: {string.Join(", ", doc.RejectedLists)}.";
        if (MessageBox.Show(this, warn, title, MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
        SetBusy(true, $"Restoring setup into {v.Settings.Database}…");
        try
        {
            var res = await V4SetupBackupService.RestoreToSqlAsync(v.Settings, v.Password, json).ConfigureAwait(true);
            SetStatus(res.Summary.Split('\n')[0], true);
            MessageBox.Show(this, res.Summary, title, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            SetStatus("Restore failed: " + LeaLog.Sanitize(ex.Message), false);
            MessageBox.Show(this, "Restore failed: " + LeaLog.Sanitize(ex.Message), title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally { SetBusy(false); }
    }

    private async Task CopySetupAsync()
    {
        const string title = "Copy Setup from Hub DB";
        if (ValidSettings(title) is not { } v) return;
        var source = SetupSourcePrompt.Ask(this, V4SqlSettings.DefaultDatabase, v.Settings.Database);
        if (source is null) return;
        if (V4SetupBackupService.CopyProblem(source, v.Settings.Database) is { } bad)
        {
            SetStatus(bad, false);
            MessageBox.Show(this, bad, title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        var warn = $"Copy the setup from '{source}' into '{v.Settings.Database}' on '{v.Settings.Server}'?\n\n" +
                   $"'{source}' is only read and is left untouched.\n" +
                   $"The settings, templates, qualifications, passwords and teachers currently in '{v.Settings.Database}' will be OVERWRITTEN. " +
                   "Student records are not copied or changed. Missing SR tables are created in the target first.";
        if (MessageBox.Show(this, warn, title, MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
        SetBusy(true, $"Copying setup from {source} into {v.Settings.Database}…");
        try
        {
            var res = await V4SetupBackupService.CopySetupFromDatabaseAsync(v.Settings, v.Password, source).ConfigureAwait(true);
            SetStatus(res.Summary.Split('\n')[0], true);
            MessageBox.Show(this, res.Summary + $"\n\n'{source}' was not changed.", title, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            SetStatus("Copy failed: " + LeaLog.Sanitize(ex.Message), false);
            MessageBox.Show(this, "Copy failed: " + LeaLog.Sanitize(ex.Message), title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally { SetBusy(false); }
    }
}

/// <summary>19 Dec 2026: asks which database to copy the setup from (pre-filled with ElectrotechnologyHUB).</summary>
internal static class SetupSourcePrompt
{
    public static string? Ask(IWin32Window owner, string defaultSource, string targetDatabase)
    {
        using var form = new Form
        {
            Text = "Copy Setup from Hub DB",
            FormBorderStyle = FormBorderStyle.FixedDialog,
            StartPosition = FormStartPosition.CenterParent,
            MinimizeBox = false,
            MaximizeBox = false,
            ShowInTaskbar = false,
            ClientSize = new Size(500, 190),
            AutoScaleMode = AutoScaleMode.None,
            BackColor = Color.White,
        };
        AppIcon.Apply(form);
        var label = new Label
        {
            Text = $"Copy the setup (settings, templates, qualifications, passwords and teachers) from this database into '{targetDatabase}'.\n" +
                   "The source database is only read and is left untouched.",
            Location = new Point(16, 14),
            Size = new Size(468, 60),
        };
        var caption = new Label { Text = "Source database:", Location = new Point(16, 86), AutoSize = true };
        var box = new TextBox { Text = defaultSource, Location = new Point(140, 82), Width = 340, BorderStyle = BorderStyle.FixedSingle };
        var ok = UiTheme.PrimaryButton("Copy...");
        ok.DialogResult = DialogResult.OK;
        ok.SetBounds(284, 140, 96, 32);
        var cancel = UiTheme.SecondaryButton("Cancel");
        cancel.DialogResult = DialogResult.Cancel;
        cancel.SetBounds(388, 140, 96, 32);
        form.Controls.AddRange([label, caption, box, ok, cancel]);
        form.AcceptButton = ok;
        form.CancelButton = cancel;
        form.Shown += (_, _) => { box.Focus(); box.SelectAll(); };
        if (form.ShowDialog(owner) != DialogResult.OK) return null;
        return box.Text.Trim();

    }
}
