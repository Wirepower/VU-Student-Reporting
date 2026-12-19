p='SqlConnectionPanel.cs'
s=open(p).read()
s=s.replace('''    public SqlConnectionPanel(V4SqlSettings current, Action<V4SqlSettings> onSaved)
    {''','''    // 19 Dec 2026: Setup Backup & New Database
    private readonly Button _backupSetupBtn = UiTheme.SecondaryButton("Backup Setup...");
    private readonly Button _restoreSetupBtn = UiTheme.SecondaryButton("Restore Setup...");
    private readonly Button _copySetupBtn = UiTheme.SecondaryButton("Copy Setup from Hub DB...");

    public SqlConnectionPanel(V4SqlSettings current, Action<V4SqlSettings> onSaved)
    {''')
s=s.replace('''        row = SettingsLayout.AddRow(layout, row, "Status", _status);
''','''        row = SettingsLayout.AddRow(layout, row, "Status", _status);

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
''')
s=s.replace('''        _testBtn.Enabled = !busy;
        _setupBtn.Enabled = !busy;
        _saveBtn.Enabled = !busy;''','''        _testBtn.Enabled = !busy;
        _setupBtn.Enabled = !busy;
        _saveBtn.Enabled = !busy;
        _backupSetupBtn.Enabled = !busy;
        _restoreSetupBtn.Enabled = !busy;
        _copySetupBtn.Enabled = !busy;''')
helpers = r'''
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
'''
idx = s.rstrip().rfind('}')
s = s[:idx] + helpers + s[idx+1:]
open(p,'w').write(s)
