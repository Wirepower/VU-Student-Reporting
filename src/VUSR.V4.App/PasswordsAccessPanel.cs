using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>
/// Settings › Passwords &amp; Access tab (Full Admin only).
/// Manages multiple named PBKDF2-SHA256 hashed passwords stored in ElectrotechnologyHUB (SAR_AccessPasswords).
/// </summary>
internal sealed class PasswordsAccessPanel : UserControl
{
    private readonly AppSession _session;
    private readonly ListView _list = new()
    {
        Dock = DockStyle.Fill,
        View = View.Details,
        FullRowSelect = true,
        MultiSelect = false,
        GridLines = true
    };
    private readonly Label _status = new() { AutoSize = true, MaximumSize = new Size(700, 0), Padding = new Padding(0, 4, 0, 6) };
    private readonly Button _addBtn = UiTheme.PrimaryButton("Add password");
    private readonly Button _editBtn = UiTheme.SecondaryButton("Edit / Change password");
    private readonly Button _removeBtn = UiTheme.SecondaryButton("Remove");
    private readonly Button _refreshBtn = UiTheme.SecondaryButton("Refresh");
    private IReadOnlyList<AccessPasswordEntry> _entries = [];

    public PasswordsAccessPanel(AppSession session)
    {
        _session = session;
        Dock = DockStyle.Fill;
        BackColor = Color.White;
        Padding = new Padding(16);

        var header = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 1 };
        header.Controls.Add(UiTheme.Heading("Passwords & Access"));
        header.Controls.Add(new Label
        {
            AutoSize = true,
            MaximumSize = new Size(720, 0),
            Padding = new Padding(0, 4, 0, 8),
            Text = "Create named passwords stored securely (salted PBKDF2-SHA256 hashes, never plain text) in ElectrotechnologyHUB so they work on every PC. " +
                   "Normal teachers open straight into the app with no login prompt. Authorised staff press Ctrl+Shift+L or double-click v4.0.0 in the bottom corner to unlock:\n" +
                   "• Full Admin — unlocks Settings, SQL Connection, Passwords, Database Imports, Templates, unit ticks, and Authority to Sit.\n" +
                   "• Authorised Teacher — unlocks unit ticks, Authority to Sit, and Email Profiling Correspondence (Settings and Database Imports remain hidden).\n" +
                   "The built-in master fallback remains active as Full Admin so you can never be locked out."
        });

        var buttons = new FlowLayoutPanel { AutoSize = true, WrapContents = true, Padding = new Padding(0, 4, 0, 8) };
        _addBtn.AutoSize = true;
        _editBtn.AutoSize = true;
        _removeBtn.AutoSize = true;
        _refreshBtn.AutoSize = true;
        buttons.Controls.Add(_addBtn);
        buttons.Controls.Add(_editBtn);
        buttons.Controls.Add(_removeBtn);
        buttons.Controls.Add(_refreshBtn);
        header.Controls.Add(buttons);
        header.Controls.Add(_status);

        _list.Columns.Add("Display Name", 240);
        _list.Columns.Add("Access Level", 180);
        _list.Columns.Add("Last Updated (UTC)", 200);

        Controls.Add(_list);
        Controls.Add(header);

        _addBtn.Click += async (_, _) => await AddAsync();
        _editBtn.Click += async (_, _) => await EditAsync();
        _removeBtn.Click += async (_, _) => await RemoveAsync();
        _refreshBtn.Click += async (_, _) => await LoadAsync();
        _list.DoubleClick += async (_, _) => await EditAsync();

        _ = LoadAsync();
    }

    private AccessPasswordEntry? SelectedEntry()
    {
        if (_list.SelectedItems.Count == 0) return null;
        return _list.SelectedItems[0].Tag as AccessPasswordEntry;
    }

    private async Task LoadAsync()
    {
        try
        {
            _status.ForeColor = Color.DimGray;
            _status.Text = "Loading access passwords from ElectrotechnologyHUB…";
            _entries = await AccessPasswordStore.LoadAsync(_session.Store).ConfigureAwait(true);
            _list.BeginUpdate();
            _list.Items.Clear();
            foreach (var e in _entries)
            {
                var item = new ListViewItem(e.Name) { Tag = e };
                item.SubItems.Add(AccessPasswordStore.FriendlyLevel(e.Level));
                item.SubItems.Add(DateTimeOffset.TryParse(e.UpdatedUtc, out var dt) ? dt.ToLocalTime().ToString("dd/MM/yyyy HH:mm") : e.UpdatedUtc);
                _list.Items.Add(item);
            }
            _list.EndUpdate();
            _status.ForeColor = Color.ForestGreen;
            _status.Text = _entries.Count == 0
                ? "No custom passwords stored yet. Only the built-in master fallback is active."
                : $"{_entries.Count} password entr{(_entries.Count == 1 ? "y" : "ies")} loaded from ElectrotechnologyHUB.";
        }
        catch (Exception ex)
        {
            _status.ForeColor = Color.Firebrick;
            _status.Text = "Could not load passwords: " + LeaLog.Sanitize(ex.Message);
        }
    }

    private async Task AddAsync()
    {
        using var dlg = new AccessEntryDialog(null);
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            await AccessPasswordStore.AddAsync(_session.Store, dlg.DisplayName, dlg.SelectedLevel, dlg.NewPassword!).ConfigureAwait(true);
            await LoadAsync();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, LeaLog.Sanitize(ex.Message), "Add password", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private async Task EditAsync()
    {
        var entry = SelectedEntry();
        if (entry is null)
        {
            MessageBox.Show(this, "Select a password entry first.", "Edit password", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        using var dlg = new AccessEntryDialog(entry);
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            await AccessPasswordStore.UpdateAsync(_session.Store, entry.Id, dlg.DisplayName, dlg.SelectedLevel, dlg.NewPassword).ConfigureAwait(true);
            await LoadAsync();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, LeaLog.Sanitize(ex.Message), "Edit password", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private async Task RemoveAsync()
    {
        var entry = SelectedEntry();
        if (entry is null)
        {
            MessageBox.Show(this, "Select a password entry first.", "Remove password", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        var confirm = MessageBox.Show(this,
            $"Remove password entry '{entry.Name}' ({AccessPasswordStore.FriendlyLevel(entry.Level)})?",
            "Remove password", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
        if (confirm != DialogResult.Yes) return;
        try
        {
            await AccessPasswordStore.DeleteAsync(_session.Store, entry.Id).ConfigureAwait(true);
            await LoadAsync();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, LeaLog.Sanitize(ex.Message), "Remove password", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private sealed class AccessEntryDialog : Form
    {
        private readonly TextBox _name = new() { Width = 280, BorderStyle = BorderStyle.FixedSingle };
        private readonly ComboBox _level = new() { Width = 280, DropDownStyle = ComboBoxStyle.DropDownList };
        private readonly TextBox _pw = new() { Width = 280, BorderStyle = BorderStyle.FixedSingle, UseSystemPasswordChar = true };
        private readonly TextBox _confirm = new() { Width = 280, BorderStyle = BorderStyle.FixedSingle, UseSystemPasswordChar = true };
        private readonly bool _isEdit;

        public string DisplayName => _name.Text.Trim();
        public AccessLevel SelectedLevel => _level.SelectedIndex == 0 ? AccessLevel.FullAdmin : AccessLevel.AuthorisedTeacher;
        public string? NewPassword => string.IsNullOrEmpty(_pw.Text) ? null : _pw.Text;

        public AccessEntryDialog(AccessPasswordEntry? existing)
        {
            _isEdit = existing is not null;
            UiTheme.ApplyFormDefaults(this);
            Text = _isEdit ? "Edit Password Entry" : "Add Password Entry";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(420, 290);
            BackColor = Color.White;

            _level.Items.Add("Full Admin (Settings, Imports, Units, Authority to Sit)");
            _level.Items.Add("Authorised Teacher (Units, Authority to Sit, Profiling)");
            _level.SelectedIndex = existing?.Level == AccessLevel.AuthorisedTeacher ? 1 : 0;

            if (existing is not null)
                _name.Text = existing.Name;

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(16) };
            layout.Controls.Add(new Label { Text = "Display name (shown in status bar & signer picker):", AutoSize = true });
            layout.Controls.Add(_name);
            layout.Controls.Add(new Label { Text = "Access level:", AutoSize = true, Padding = new Padding(0, 8, 0, 0) });
            layout.Controls.Add(_level);
            layout.Controls.Add(new Label { Text = _isEdit ? "New password (leave blank to keep current):" : "Password (minimum 4 characters):", AutoSize = true, Padding = new Padding(0, 8, 0, 0) });
            layout.Controls.Add(_pw);
            layout.Controls.Add(new Label { Text = "Confirm password:", AutoSize = true, Padding = new Padding(0, 8, 0, 0) });
            layout.Controls.Add(_confirm);

            var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(16, 6, 16, 14) };
            var ok = UiTheme.PrimaryButton("Save");
            var cancel = UiTheme.SecondaryButton("Cancel");
            ok.Width = 90;
            cancel.Width = 90;
            ok.Click += (_, _) => ValidateAndClose();
            cancel.Click += (_, _) => { DialogResult = DialogResult.Cancel; Close(); };
            buttons.Controls.Add(cancel);
            buttons.Controls.Add(ok);

            AcceptButton = ok;
            CancelButton = cancel;
            Controls.Add(layout);
            Controls.Add(buttons);
        }

        private void ValidateAndClose()
        {
            if (string.IsNullOrWhiteSpace(_name.Text))
            {
                MessageBox.Show(this, "Display name is required.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (!_isEdit && string.IsNullOrEmpty(_pw.Text))
            {
                MessageBox.Show(this, "Password is required.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (!string.IsNullOrEmpty(_pw.Text))
            {
                if (_pw.Text.Length < AccessPasswordStore.MinPasswordLength)
                {
                    MessageBox.Show(this, $"Password must be at least {AccessPasswordStore.MinPasswordLength} characters.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                if (_pw.Text != _confirm.Text)
                {
                    MessageBox.Show(this, "Passwords do not match.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
