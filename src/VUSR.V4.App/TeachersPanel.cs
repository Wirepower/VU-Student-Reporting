using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>
/// Settings › Teachers tab (Full Admin only).
/// Views and edits SAR_TeacherList stored in ElectrotechnologyHUB.
/// V4 update (19 Dec 2026): the list starts with the Cert III teachers from Electrotechnology Hub (dbo.HubItems, read only), merged with
/// teachers added or edited here. Changes are only saved to V4's own SAR_TeacherList rows, never to the Hub's teacher records.
/// </summary>
internal sealed class TeachersPanel : UserControl
{
    private readonly AppSession _session;
    // 19 Dec 2026 (Frank: add an Authorised Teacher checkbox, remove the Source column): a grid with a directly clickable checkbox.
    private readonly DataGridView _list = new()
    {
        Dock = DockStyle.Fill,
        AllowUserToAddRows = false,
        AllowUserToDeleteRows = false,
        AllowUserToResizeRows = false,
        RowHeadersVisible = false,
        MultiSelect = false,
        SelectionMode = DataGridViewSelectionMode.FullRowSelect,
        AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
        BackgroundColor = Color.White,
        BorderStyle = BorderStyle.FixedSingle,
        EditMode = DataGridViewEditMode.EditOnEnter
    };
    private const int AuthorisedColumn = 2;
    private bool _loading;
    private readonly Label _status = new() { AutoSize = true, MaximumSize = new Size(700, 0), Padding = new Padding(0, 4, 0, 6) };
    private readonly Button _addBtn = UiTheme.PrimaryButton("Add teacher");
    private readonly Button _editBtn = UiTheme.SecondaryButton("Edit");
    private readonly Button _removeBtn = UiTheme.SecondaryButton("Remove");
    private readonly Button _refreshBtn = UiTheme.SecondaryButton("Refresh");

    private sealed record TeacherRow(string Id, string Name, string Email, bool Authorised);

    public TeachersPanel(AppSession session)
    {
        _session = session;
        Dock = DockStyle.Fill;
        BackColor = Color.White;
        Padding = new Padding(16);

        var header = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 1 };
        header.Controls.Add(UiTheme.Heading("Teachers"));
        header.Controls.Add(new Label
        {
            AutoSize = true,
            MaximumSize = new Size(700, 0),
            Padding = new Padding(0, 4, 0, 8),
            Text = "Teachers listed here appear in the Teacher dropdown on the main page and as selectable signers for Authority to Sit letters. " +
                   "Tick Authorised Teacher for the teachers who may be picked as the Authorized Teacher on Authority to Sit letters; the tick is saved straight away. The Cert III teachers from Electrotechnology Hub are loaded automatically. Teachers you add or edit here are saved in Student Reporting only; the Hub's own teacher records are never changed."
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

        _list.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Teacher Name", ReadOnly = true, FillWeight = 40 });
        _list.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Email Address", ReadOnly = true, FillWeight = 40 });
        _list.Columns.Add(new DataGridViewCheckBoxColumn { HeaderText = "Authorised Teacher", FillWeight = 20 });
        _list.CurrentCellDirtyStateChanged += (_, _) => { if (_list.IsCurrentCellDirty) _list.CommitEdit(DataGridViewDataErrorContexts.Commit); };
        _list.CellValueChanged += async (_, e) => await AuthorisedToggledAsync(e.RowIndex, e.ColumnIndex);
        _list.DataError += (_, e) => e.ThrowException = false;

        Controls.Add(_list);
        Controls.Add(header);

        _addBtn.Click += async (_, _) => await AddAsync();
        _editBtn.Click += async (_, _) => await EditAsync();
        _removeBtn.Click += async (_, _) => await RemoveAsync();
        _refreshBtn.Click += async (_, _) => await LoadAsync();
        _list.DoubleClick += async (_, _) => await EditAsync();

        _ = LoadAsync();
    }

    private TeacherRow? SelectedRow() => _list.CurrentRow?.Tag as TeacherRow ?? (_list.SelectedRows.Count > 0 ? _list.SelectedRows[0].Tag as TeacherRow : null);

    private async Task LoadAsync()
    {
        try
        {
            _status.ForeColor = Color.DimGray;
            _status.Text = "Loading teachers…";
            if (_session.Store is CachingSiteStore cached) cached.Invalidate(SharePointSchema.TeacherList);   // Refresh reads the Hub teachers again
            var rows = await _session.Store.GetItemsAsync(SharePointSchema.TeacherList).ConfigureAwait(true);
            _loading = true;
            _list.Rows.Clear();
            var parsed = new List<TeacherRow>();
            foreach (var r in rows)
            {
                var id = r.TryGetValue("id", out var iv) ? iv?.ToString()?.Trim() ?? "" : "";
                var name = HubTeachers.NameOf(r);
                var email = r.TryGetValue("Email", out var ev) ? ev?.ToString()?.Trim() ?? "" : "";
                if (string.IsNullOrWhiteSpace(name)) continue;
                parsed.Add(new TeacherRow(id, name, email, HubTeachers.IsAuthorisedTeacher(r)));
            }
            foreach (var t in parsed.OrderBy(x => x.Name, StringComparer.OrdinalIgnoreCase))
            {
                var i = _list.Rows.Add(t.Name, t.Email, t.Authorised);
                _list.Rows[i].Tag = t;
            }
            _loading = false;
            _status.ForeColor = Color.ForestGreen;
            _status.Text = $"{parsed.Count} teacher(s) loaded, {parsed.Count(t => t.Authorised)} authorised for Authority to Sit.";
        }
        catch (Exception ex)
        {
            _loading = false;
            _status.ForeColor = Color.Firebrick;
            _status.Text = "Could not load teachers: " + LeaLog.Sanitize(ex.Message);
        }
    }

    /// <summary>Saves the Authorised Teacher tick straight away, in V4's own SAR_TeacherList (a Hub teacher gets a V4 row; dbo.HubItems is never written).</summary>
    private async Task AuthorisedToggledAsync(int rowIndex, int columnIndex)
    {
        if (_loading || columnIndex != AuthorisedColumn || rowIndex < 0 || rowIndex >= _list.Rows.Count) return;
        var row = _list.Rows[rowIndex];
        if (row.Tag is not TeacherRow t) return;
        var on = row.Cells[AuthorisedColumn].Value is true;
        if (on == t.Authorised) return;
        try
        {
            await _session.Store.UpdateItemFieldsAsync(SharePointSchema.TeacherList, t.Id,
                new Dictionary<string, object?> { [HubTeachers.AuthorisedField] = HubTeachers.AuthorisedValue(on) }).ConfigureAwait(true);
            await LoadAsync();   // reload so a Hub teacher now points at its V4 row (a second tick updates that row, no duplicate)
            return;
            _status.ForeColor = Color.ForestGreen;
            _status.Text = $"{_list.Rows.Count} teacher(s) loaded, {_list.Rows.Cast<DataGridViewRow>().Count(x => x.Tag is TeacherRow r && r.Authorised)} authorised for Authority to Sit.";
        }
        catch (Exception ex)
        {
            _loading = true;
            row.Cells[AuthorisedColumn].Value = t.Authorised;
            _loading = false;
            MessageBox.Show(this, "Could not save the Authorised Teacher tick: " + LeaLog.Sanitize(ex.Message), "Teachers", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private async Task AddAsync()
    {
        var result = PromptTeacher("Add Teacher", "", "", false);
        if (result is null) return;
        try
        {
            var fields = HubTeachers.NewTeacherFields(result.Value.Name, result.Value.Email);
            fields[HubTeachers.AuthorisedField] = HubTeachers.AuthorisedValue(result.Value.Authorised);
            await _session.Store.AddItemsAsync(SharePointSchema.TeacherList, [fields]).ConfigureAwait(true);
            await LoadAsync();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, LeaLog.Sanitize(ex.Message), "Add teacher", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private async Task EditAsync()
    {
        var row = SelectedRow();
        if (row is null) return;
        var result = PromptTeacher("Edit Teacher", row.Name, row.Email, row.Authorised);
        if (result is null) return;
        try
        {
            await _session.Store.UpdateItemFieldsAsync(SharePointSchema.TeacherList, row.Id,
                new Dictionary<string, object?> { ["Title"] = result.Value.Name, ["Teacher_Full_Name"] = result.Value.Name, ["Email"] = result.Value.Email, [HubTeachers.AuthorisedField] = HubTeachers.AuthorisedValue(result.Value.Authorised) }).ConfigureAwait(true);
            await LoadAsync();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, LeaLog.Sanitize(ex.Message), "Edit teacher", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private async Task RemoveAsync()
    {
        var row = SelectedRow();
        if (row is null) return;
        if (MessageBox.Show(this, $"Remove teacher '{row.Name}'?", "Remove teacher", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            return;
        try
        {
            await _session.Store.DeleteItemsAsync(SharePointSchema.TeacherList, [row.Id]).ConfigureAwait(true);
            await LoadAsync();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, LeaLog.Sanitize(ex.Message), "Remove teacher", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private (string Name, string Email, bool Authorised)? PromptTeacher(string title, string initialName, string initialEmail, bool initialAuthorised)
    {
        using var f = new Form
        {
            Text = title,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false,
            MinimizeBox = false,
            StartPosition = FormStartPosition.CenterParent,
            ClientSize = new Size(420, 225),
            BackColor = Color.White
        };
        UiTheme.ApplyFormDefaults(f);
        var nameBox = new TextBox { Width = 320, Text = initialName, BorderStyle = BorderStyle.FixedSingle };
        var emailBox = new TextBox { Width = 320, Text = initialEmail, BorderStyle = BorderStyle.FixedSingle };
        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(16) };
        layout.Controls.Add(new Label { Text = "Teacher name:", AutoSize = true });
        layout.Controls.Add(nameBox);
        layout.Controls.Add(new Label { Text = "Email address:", AutoSize = true, Padding = new Padding(0, 8, 0, 0) });
        layout.Controls.Add(emailBox);
        var authorisedBox = new CheckBox { Text = "Authorised Teacher (can sign Authority to Sit letters)", AutoSize = true, Checked = initialAuthorised, Padding = new Padding(0, 10, 0, 0) };
        layout.Controls.Add(authorisedBox);
        var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(16, 4, 16, 12) };
        var ok = UiTheme.PrimaryButton("Save");
        var cancel = UiTheme.SecondaryButton("Cancel");
        ok.Width = 90;
        cancel.Width = 90;
        ok.Click += (_, _) =>
        {
            if (string.IsNullOrWhiteSpace(nameBox.Text)) { MessageBox.Show(f, "Name is required.", title); return; }
            f.DialogResult = DialogResult.OK;
            f.Close();
        };
        cancel.Click += (_, _) => { f.DialogResult = DialogResult.Cancel; f.Close(); };
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(ok);
        f.AcceptButton = ok;
        f.CancelButton = cancel;
        f.Controls.Add(layout);
        f.Controls.Add(buttons);
        return f.ShowDialog(this) == DialogResult.OK ? (nameBox.Text.Trim(), emailBox.Text.Trim(), authorisedBox.Checked) : null;
    }
}
