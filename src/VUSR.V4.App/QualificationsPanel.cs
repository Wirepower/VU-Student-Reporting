using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>
/// test18 Settings tab: qualification codes, their units and Authority to Sit gating rules. UEE30820 is seeded with the
/// test17 rules. Changes are kept per qualification while you switch, and stored when Settings is saved.
/// </summary>
internal sealed class QualificationsPanel : UserControl
{
    private const string NoneItem = "(none)";

    private readonly AppSession _session;
    private readonly ComboBox _picker = new() { DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly Button _add = UiTheme.SecondaryButton("Add qualification");
    private readonly Button _delete = UiTheme.SecondaryButton("Delete");
    private readonly Button _restore = UiTheme.SecondaryButton("Restore UEE30820 rules");
    private readonly TextBox _code = SettingsLayout.Box();
    private readonly TextBox _title = SettingsLayout.Box();
    private readonly TextBox _units = new()
    {
        Multiline = true, ScrollBars = ScrollBars.Vertical, BorderStyle = BorderStyle.FixedSingle, Height = 150, AcceptsReturn = true
    };
    private readonly TextBox _order = new()
    {
        Multiline = true, ScrollBars = ScrollBars.Vertical, BorderStyle = BorderStyle.FixedSingle, Height = 60
    };
    private readonly ComboBox _swpLet = new() { DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly ComboBox _lep = new() { DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly ComboBox _licensed = new() { DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly CheckedListBox _addressUnits = new() { CheckOnClick = true, Height = 150, IntegralHeight = false, BorderStyle = BorderStyle.FixedSingle };
    private readonly Button _tickAllAddress = UiTheme.SecondaryButton("Tick all");
    private readonly Button _untickAllAddress = UiTheme.SecondaryButton("Untick all");
    private readonly CheckBox _useTabDv = new() { AutoSize = true, Text = "Use the DV units on the LEA/Profiling Thresholds tab" };
    private readonly TextBox _reduced = SettingsLayout.Box();
    private readonly TextBox _exemplarId = SettingsLayout.Box();
    private readonly Label _status = new() { AutoSize = true, MaximumSize = new Size(560, 0), Padding = new Padding(0, 6, 0, 6) };

    private List<QualificationDefinition> _working = new() { Qualifications.Uee30820 };
    private readonly HashSet<string> _dirty = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _deleted = new(StringComparer.OrdinalIgnoreCase);
    private int _index;
    private bool _filling;
    private bool _loaded;

    public QualificationsPanel(AppSession session)
    {
        _session = session;
        Dock = DockStyle.Fill;
        BackColor = Color.White;

        var layout = SettingsLayout.Fields();
        var row = 0;
        row = SettingsLayout.AddHeading(layout, row, "Qualifications");
        var intro = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(560, 0),
            Padding = new Padding(0, 2, 0, 6),
            Text = "The qualifications are the Electrotechnology Hub packages (Draft, Active and Superseded Cert III packages), so a new " +
                   "qualification is added by adding its package, and its title and units come from the package. UEE30820 keeps its own row. " +
                   "Each qualification has its own units, completion order and Authority to Sit rules. Student Units uses the " +
                   "qualification on the student's agreement (Course code). A code that is not listed here uses UEE30820. " +
                   "A qualification without an SWP/LET trigger unit and address-panel units shows no Authority buttons."
        };
        row = SettingsLayout.AddFull(layout, row, intro, column: 0);

        _add.Width = 150; _delete.Width = 90; _restore.Width = 190;
        var top = new FlowLayoutPanel { AutoSize = true, WrapContents = true, Dock = DockStyle.Fill, Margin = new Padding(0, 2, 0, 2) };
        top.Controls.AddRange(new Control[] { _restore }); // 7.0.0: add or delete a package instead (Settings › Packages)
        row = SettingsLayout.AddRow(layout, row, "Qualification", _picker);
        row = SettingsLayout.AddFull(layout, row, top);
        row = SettingsLayout.AddRow(layout, row, "Qualification code", _code, "For example UEE30820. Matches the Course code on the agreements file.");
        row = SettingsLayout.AddRow(layout, row, "Qualification title", _title);
        row = SettingsLayout.AddRow(layout, row, "Units (one per line)", _units,
            "Type or paste one unit per line as CODE - Title. This is the Student Units order (left column first, then right).");
        row = SettingsLayout.AddRow(layout, row, "Completion order", _order,
            "Unit codes separated by commas, in the order they must be completed. Leave blank to use the unit order above.");
        row = SettingsLayout.AddRow(layout, row, "SWP/LET trigger unit", _swpLet,
            "When this unit is ticked the LEA (SWP/LET) average threshold applies. UEE30820: UEEEL0012.");
        row = SettingsLayout.AddRow(layout, row, "LEP trigger unit", _lep,
            "When this unit is ticked the Licensed (LEP) average threshold applies. UEE30820: UEEEL0039.");
        row = SettingsLayout.AddRow(layout, row, "Licensed checkbox unit", _licensed,
            "With the LEP trigger unit, this unit shows the Licensed (LEP) checkbox. UEE30820: UEEEL0014.");
        row = SettingsLayout.AddRow(layout, row, "Address-panel units", _addressUnits,
            "All ticked units here must be ticked on Student Units before the address and Authority section appears.");
        _tickAllAddress.Width = 100; _untickAllAddress.Width = 100;
        var addrButtons = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0, 0, 0, 4) };
        addrButtons.Controls.AddRange(new Control[] { _tickAllAddress, _untickAllAddress });
        row = SettingsLayout.AddFull(layout, row, addrButtons);
        row = SettingsLayout.AddFull(layout, row, _useTabDv);
        row = SettingsLayout.AddRow(layout, row, "Reduced-threshold units", _reduced,
            "Comma-separated codes checked against the DV minimum % and left out of the average. Used when the box above is not ticked.");
        row = SettingsLayout.AddRow(layout, row, "Exemplar qualification ID", _exemplarId,
            "Optional. Leave blank to use the ID on the Exemplar tab.");
        row = SettingsLayout.AddFull(layout, row, _status);
        Controls.Add(SettingsLayout.ScrollHost(layout));

        _picker.SelectedIndexChanged += (_, _) => OnPick();
        _add.Click += (_, _) => AddQualification();
        _delete.Click += (_, _) => DeleteQualification();
        _restore.Click += (_, _) => RestoreUee30820();
        _units.Leave += (_, _) => { if (!_filling) { Commit(); Fill(Current); } };
        _tickAllAddress.Click += (_, _) => SetAllAddress(true);
        _untickAllAddress.Click += (_, _) => SetAllAddress(false);
        _useTabDv.CheckedChanged += (_, _) => _reduced.Enabled = !_useTabDv.Checked;
        foreach (var c in new Control[] { _title, _order, _reduced, _exemplarId, _code })
            c.TextChanged += (_, _) => MarkDirty();
        foreach (var c in new[] { _swpLet, _lep, _licensed })
            c.SelectedIndexChanged += (_, _) => MarkDirty();
        _addressUnits.ItemCheck += (_, _) => MarkDirty();
        _useTabDv.CheckedChanged += (_, _) => MarkDirty();

        FillPicker();
        Fill(Current);
        _ = LoadAsync();
    }

    private QualificationDefinition Current => _working[Math.Clamp(_index, 0, _working.Count - 1)];

    /// <summary>The working list (including unsaved edits) so the Profiling Units tab can show new qualifications.</summary>
    public IReadOnlyList<QualificationDefinition> Working()
    {
        if (_loaded) Commit();
        return _working.ToList();
    }

    private async Task LoadAsync()
    {
        try
        {
            var all = await QualificationStore.LoadAllAsync(_session.Store);
            if (IsDisposed) return;
            _working = all.ToList();
            _index = Math.Max(0, _working.FindIndex(q => q.IsUee30820));
            FillPicker();
            Fill(Current);
        }
        catch
        {
            // Built-in UEE30820 stays in place.
        }
        _loaded = true;
    }

    private void MarkDirty()
    {
        if (_filling || !_loaded) return;
        _dirty.Add(Current.Code);
    }

    private void FillPicker()
    {
        _filling = true;
        try
        {
            _picker.Items.Clear();
            foreach (var q in _working) _picker.Items.Add(q.DisplayName);
            _picker.SelectedIndex = _working.Count == 0 ? -1 : Math.Clamp(_index, 0, _working.Count - 1);
        }
        finally { _filling = false; }
    }

    private void Fill(QualificationDefinition q)
    {
        _filling = true;
        try
        {
            _code.Text = q.Code;
            _code.ReadOnly = true;
            var fromPackage = !q.IsUee30820 && _session.Host.IsPackageBacked(q.Code);
            _title.Text = q.Title;
            _title.ReadOnly = fromPackage;
            _units.Text = Qualifications.FormatUnitLines(q.Units);
            _units.ReadOnly = fromPackage;
            _order.Text = string.Join(", ", q.CompletionOrder);
            FillUnitCombo(_swpLet, q, q.SwpLetTriggerUnit);
            FillUnitCombo(_lep, q, q.LepTriggerUnit);
            FillUnitCombo(_licensed, q, q.LicensedGateUnit);
            _addressUnits.Items.Clear();
            var addr = new HashSet<string>(q.AddressPanelUnits, StringComparer.OrdinalIgnoreCase);
            foreach (var u in q.Units)
                _addressUnits.Items.Add(u.Code, addr.Contains(u.Code));
            _useTabDv.Checked = q.UsesThresholdsTabDvUnits;
            _reduced.Text = string.Join(", ", q.ReducedThresholdUnits ?? Array.Empty<string>());
            _reduced.Enabled = !_useTabDv.Checked;
            _exemplarId.Text = q.ExemplarQualificationId;
            _delete.Enabled = !q.IsUee30820;
            ShowStatus(q);
        }
        finally { _filling = false; }
    }

    private void ShowStatus(QualificationDefinition q)
    {
        var problems = Qualifications.Validate(q);
        if (problems.Count > 0)
        {
            _status.ForeColor = UiTheme.Error;
            _status.Text = string.Join(Environment.NewLine, problems);
        }
        else if (!q.HasGatingRules)
        {
            _status.ForeColor = UiTheme.Warn;
            _status.Text = "Authority to Sit is not set up for " + q.Code + ": choose the SWP/LET trigger unit and tick the address-panel units. " +
                           "Until then Student Units shows a note instead of the Authority buttons.";
        }
        else
        {
            _status.ForeColor = UiTheme.Ready;
            _status.Text = q.Units.Count + " unit(s). Authority to Sit rules are set.";
        }
    }

    private static void FillUnitCombo(ComboBox combo, QualificationDefinition q, string selected)
    {
        combo.Items.Clear();
        combo.Items.Add(NoneItem);
        foreach (var u in q.Units) combo.Items.Add(u.Code);
        var index = combo.Items.IndexOf(Qualifications.NormalizeCode(selected));
        combo.SelectedIndex = index > 0 ? index : 0;
    }

    private static string ComboCode(ComboBox combo) =>
        combo.SelectedItem is string s && s != NoneItem ? s : "";

    /// <summary>Copies the fields back into the working list.</summary>
    private void Commit()
    {
        if (_working.Count == 0) return;
        var q = Current;
        var units = Qualifications.ParseUnitLines(_units.Text);
        var unitCodes = new HashSet<string>(units.Select(u => u.Code), StringComparer.OrdinalIgnoreCase);
        var address = new List<string>();
        for (var i = 0; i < _addressUnits.Items.Count; i++)
            if (_addressUnits.GetItemChecked(i) && _addressUnits.Items[i] is string code && unitCodes.Contains(code))
                address.Add(code);
        // Units that were ticked for the address panel but are no longer on the list are dropped.
        string Keep(string code) => unitCodes.Contains(code) ? code : "";
        var unitsChanged = !units.Select(u => u.Code + "|" + u.Title).SequenceEqual(q.Units.Select(u => u.Code + "|" + u.Title));
        var updated = new QualificationDefinition
        {
            Code = q.IsUee30820 ? q.Code : Qualifications.NormalizeCode(_code.Text),
            Title = _title.Text.Trim(),
            Units = units,
            CompletionOrder = LeaThresholds.ParseUnitCodes(_order.Text),
            SwpLetTriggerUnit = Keep(ComboCode(_swpLet)),
            LepTriggerUnit = Keep(ComboCode(_lep)),
            LicensedGateUnit = Keep(ComboCode(_licensed)),
            AddressPanelUnits = address,
            ReducedThresholdUnits = _useTabDv.Checked ? null : LeaThresholds.ParseUnitCodes(_reduced.Text),
            ExemplarQualificationId = _exemplarId.Text.Trim()
        };
        if (unitsChanged) _dirty.Add(updated.Code);
        if (!string.Equals(updated.Code, q.Code, StringComparison.OrdinalIgnoreCase))
        {
            _deleted.Add(q.Code);
            _dirty.Add(updated.Code);
        }
        _working[_index] = updated;
    }

    private void OnPick()
    {
        if (_filling) return;
        Commit();
        _index = Math.Max(0, _picker.SelectedIndex);
        FillPicker();
        Fill(Current);
    }

    private void AddQualification()
    {
        var code = PromptText("Add qualification", "Qualification code (for example UEE30825):");
        if (string.IsNullOrWhiteSpace(code)) return;
        code = Qualifications.NormalizeCode(code);
        if (_working.Any(q => string.Equals(q.Code, code, StringComparison.OrdinalIgnoreCase)))
        {
            MessageBox.Show(this, code + " is already listed.", "Qualifications", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        Commit();
        _working.Add(Qualifications.NewQualification(code, ""));
        _deleted.Remove(code);
        _dirty.Add(code);
        _index = _working.Count - 1;
        FillPicker();
        Fill(Current);
        _title.Focus();
    }

    private void DeleteQualification()
    {
        var q = Current;
        if (q.IsUee30820) return;
        if (MessageBox.Show(this, "Delete " + q.DisplayName + "? Students in this qualification will use the UEE30820 rules.",
                "Qualifications", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            return;
        _working.RemoveAt(_index);
        _dirty.Remove(q.Code);
        _deleted.Add(q.Code);
        _index = Math.Max(0, _working.FindIndex(x => x.IsUee30820));
        FillPicker();
        Fill(Current);
    }

    private void RestoreUee30820()
    {
        if (MessageBox.Show(this, "Restore the built-in UEE30820 units and rules (the same as test17)? Your UEE30820 edits will be replaced.",
                "Qualifications", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            return;
        Commit();
        var i = _working.FindIndex(q => q.IsUee30820);
        if (i < 0) { _working.Insert(0, Qualifications.Uee30820); i = 0; }
        else _working[i] = Qualifications.Uee30820;
        _dirty.Add(Qualifications.Uee30820Code);
        _index = i;
        FillPicker();
        Fill(Current);
    }

    private void SetAllAddress(bool on)
    {
        for (var i = 0; i < _addressUnits.Items.Count; i++)
            _addressUnits.SetItemChecked(i, on);
        MarkDirty();
    }

    /// <summary>Checks every qualification. Returns a message, or null when all can be saved.</summary>
    public string? ValidateAll()
    {
        if (!_loaded) return null;
        Commit();
        foreach (var q in _working.Where(q => _dirty.Contains(q.Code)))
        {
            var problems = Qualifications.Validate(q);
            if (problems.Count > 0)
                return q.DisplayName + ":" + Environment.NewLine + string.Join(Environment.NewLine, problems);
        }
        var dup = _working.GroupBy(q => q.Code, StringComparer.OrdinalIgnoreCase).FirstOrDefault(g => g.Count() > 1);
        return dup is null ? null : dup.Key + " is listed more than once.";
    }

    /// <summary>Saves changed qualifications. Only runs after the stored values have loaded.</summary>
    public async Task SaveAsync()
    {
        if (!_loaded) return;
        Commit();
        foreach (var code in _deleted.ToList())
            if (!_working.Any(q => string.Equals(q.Code, code, StringComparison.OrdinalIgnoreCase)))
                await QualificationStore.DeleteAsync(_session.Store, code);
        foreach (var q in _working.Where(q => _dirty.Contains(q.Code)))
            await QualificationStore.SaveAsync(_session.Store, q);
        _dirty.Clear();
        _deleted.Clear();
    }

    private string? PromptText(string title, string label)
    {
        using var form = new Form
        {
            Text = title,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            StartPosition = FormStartPosition.CenterParent,
            MinimizeBox = false,
            MaximizeBox = false,
            AutoScaleMode = AutoScaleMode.None,
            ClientSize = new Size(380, 120),
            Font = UiTheme.BodyFont,
            BackColor = Color.White
        };
        AppIcon.Apply(form);   // 19 Dec 2026: V4 app icon
        var lbl = new Label { Text = label, AutoSize = true, Location = new Point(12, 12) };
        var box = new TextBox { Location = new Point(12, 36), Width = 350, BorderStyle = BorderStyle.FixedSingle };
        var ok = UiTheme.PrimaryButton("Add");
        ok.Location = new Point(172, 76); ok.Width = 90; ok.DialogResult = DialogResult.OK;
        var cancel = UiTheme.SecondaryButton("Cancel");
        cancel.Location = new Point(272, 76); cancel.Width = 90; cancel.DialogResult = DialogResult.Cancel;
        form.Controls.AddRange(new Control[] { lbl, box, ok, cancel });
        form.AcceptButton = ok;
        form.CancelButton = cancel;
        SrDpi.Manage(form);   // 4.0.0 (6 Dec 9:21am): scaled with the screen by SrDpi
        return form.ShowDialog(FindForm()) == DialogResult.OK ? box.Text.Trim() : null;
    }
}
