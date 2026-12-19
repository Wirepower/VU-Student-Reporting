using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>
/// Settings tab listing the units of the chosen qualification (test18 adds the qualification picker; UEE30820 is first). Each row has an Include in email tick box and editable improvement text
/// used by the Profiling Correspondence email.
/// </summary>
internal sealed class ProfilingUnitsPanel : UserControl
{
    private sealed class Row
    {
        public required string Code { get; init; }
        public required CheckBox Include { get; init; }
        public required TextBox Text { get; init; }
    }

    private readonly AppSession _session;
    private readonly List<Row> _rows = new();
    private readonly Panel _scroll = new() { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Color.White };
    private readonly TableLayoutPanel _grid = new()
    {
        Dock = DockStyle.Top,
        AutoSize = true,
        ColumnCount = 2,
        Padding = new Padding(8, 4, 8, 8)
    };
    private bool _loaded;
    private readonly ComboBox _qualPicker = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 420 };
    private readonly Func<IReadOnlyList<QualificationDefinition>?>? _liveQualifications;
    private List<QualificationDefinition> _qualifications = new() { Qualifications.Uee30820 };
    private QualificationDefinition _current = Qualifications.Uee30820;
    private readonly Dictionary<string, IReadOnlyList<ProfilingUnitSetting>> _edits = new(StringComparer.OrdinalIgnoreCase);
    private bool _switching;

    public ProfilingUnitsPanel(AppSession session, Func<IReadOnlyList<QualificationDefinition>?>? liveQualifications = null)
    {
        _session = session;
        _liveQualifications = liveQualifications;
        Dock = DockStyle.Fill;
        BackColor = Color.White;

        var hint = new Label
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            MaximumSize = new Size(640, 0),
            Padding = new Padding(12, 10, 12, 6),
            Text = "These units are used by the Profiling Correspondence email. A unit is listed in the email only when its " +
                   "Include in email box is ticked and the student is under target for that unit. The improvement text is " +
                   "what the student sees for that unit. Each qualification has its own list: choose it in Qualification. " +
                   "The email uses the list for the student's own qualification. Save on this Settings screen stores your changes."
        };

        var pickerLabel = new Label { Text = "Qualification:", AutoSize = true, Padding = new Padding(0, 6, 6, 0) };
        _qualPicker.SelectedIndexChanged += async (_, _) => await OnQualificationChangedAsync();
        var pickerRow = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(12, 0, 12, 6), WrapContents = true };
        pickerRow.Controls.AddRange(new Control[] { pickerLabel, _qualPicker });
        VisibleChanged += (_, _) => { if (Visible) RefreshPicker(); };

        var tickAll = UiTheme.SecondaryButton("Tick all");
        tickAll.AutoSize = true;
        tickAll.Click += (_, _) => { foreach (var r in _rows) r.Include.Checked = true; };
        var untickAll = UiTheme.SecondaryButton("Untick all");
        untickAll.AutoSize = true;
        untickAll.Click += (_, _) => { foreach (var r in _rows) r.Include.Checked = false; };
        var restore = UiTheme.SecondaryButton("Restore default text");
        restore.AutoSize = true;
        restore.Click += (_, _) => RestoreDefaults();
        var bar = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(12, 0, 12, 6), WrapContents = true };
        bar.Controls.AddRange(new Control[] { tickAll, untickAll, restore });

        _grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150));
        _grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        _scroll.Controls.Add(_grid);

        Controls.Add(_scroll);
        Controls.Add(bar);
        Controls.Add(pickerRow);
        Controls.Add(hint);
        FillPicker();
        BuildRows(ProfilingCorrespondence.DefaultUnitSettings());
        _ = LoadAsync();
    }

    private void BuildRows(IReadOnlyList<ProfilingUnitSetting> settings)
    {
        _grid.SuspendLayout();
        _grid.Controls.Clear();
        _grid.RowStyles.Clear();
        _rows.Clear();
        var titles = BuiltInDefaults.Units.ToDictionary(u => u.Code, u => u.Title, StringComparer.OrdinalIgnoreCase);
        foreach (var unit in _current.Units)
            if (!_current.IsUee30820 || !titles.ContainsKey(unit.Code))
                titles[unit.Code] = unit.Title;
        var row = 0;
        foreach (var s in settings)
        {
            titles.TryGetValue(s.Code, out var title);
            var include = new CheckBox
            {
                Text = "Include in email",
                AutoSize = true,
                Checked = s.Include,
                Margin = new Padding(0, 8, 8, 0),
                Anchor = AnchorStyles.Left | AnchorStyles.Top
            };
            var heading = new Label
            {
                Text = s.Code + ": " + title,
                AutoSize = true,
                Font = new Font(UiTheme.BodyFont, FontStyle.Bold),
                ForeColor = UiTheme.Accent,
                Margin = new Padding(0, 10, 0, 2)
            };
            var text = new TextBox
            {
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                BorderStyle = BorderStyle.FixedSingle,
                Height = 64,
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 0, 0, 4),
                Text = (s.Text ?? "").Replace("\r\n", "\n").Replace("\n", Environment.NewLine)
            };
            include.CheckedChanged += (_, _) => text.BackColor = include.Checked ? Color.White : UiTheme.Surface;
            text.BackColor = s.Include ? Color.White : UiTheme.Surface;

            _grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            _grid.Controls.Add(heading, 0, row);
            _grid.SetColumnSpan(heading, 2);
            row++;
            _grid.RowStyles.Add(new RowStyle(SizeType.Absolute, (float)(70 * SrDpi.ScaleOf(_grid))));   // 4.0.0: rows added at the current scale
            _grid.Controls.Add(include, 0, row);
            _grid.Controls.Add(text, 1, row);
            row++;
            _rows.Add(new Row { Code = s.Code, Include = include, Text = text });
        }
        _grid.ResumeLayout(true);
    }

    private async Task LoadAsync()
    {
        try
        {
            _qualifications = (await QualificationStore.LoadAllAsync(_session.Store)).ToList();
            if (IsDisposed) return;
            _current = _qualifications.FirstOrDefault(q => q.IsUee30820) ?? Qualifications.Uee30820;
            FillPicker();
            var saved = await ProfilingCorrespondenceStore.LoadUnitsAsync(_session.Store, _current);
            if (IsDisposed) return;
            BuildRows(saved);
        }
        catch
        {
            // Defaults stay in place.
        }
        _loaded = true;
    }

    private void FillPicker()
    {
        _switching = true;
        try
        {
            _qualPicker.Items.Clear();
            foreach (var q in _qualifications)
                _qualPicker.Items.Add(q.DisplayName);
            var index = _qualifications.FindIndex(q => string.Equals(q.Code, _current.Code, StringComparison.OrdinalIgnoreCase));
            _qualPicker.SelectedIndex = index >= 0 ? index : (_qualPicker.Items.Count > 0 ? 0 : -1);
        }
        finally
        {
            _switching = false;
        }
    }

    /// <summary>Picks up qualifications added or changed on the Qualifications tab before Save.</summary>
    private void RefreshPicker()
    {
        var live = _liveQualifications?.Invoke();
        if (live is null || live.Count == 0) return;
        var list = Qualifications.WithUee30820(live).ToList();
        if (list.Select(q => q.DisplayName + "|" + string.Join(",", q.UnitCodes))
            .SequenceEqual(_qualifications.Select(q => q.DisplayName + "|" + string.Join(",", q.UnitCodes))))
            return;
        if (_loaded) _edits[_current.Code] = Current();
        _qualifications = list;
        _current = _qualifications.FirstOrDefault(q => string.Equals(q.Code, _current.Code, StringComparison.OrdinalIgnoreCase))
                   ?? _qualifications[0];
        FillPicker();
        if (_loaded && _edits.TryGetValue(_current.Code, out var kept))
            BuildRows(ProfilingCorrespondence.MergeUnitSettings(kept, _current));
    }

    private async Task OnQualificationChangedAsync()
    {
        if (_switching || !_loaded) return;
        var index = _qualPicker.SelectedIndex;
        if (index < 0 || index >= _qualifications.Count) return;
        var next = _qualifications[index];
        if (string.Equals(next.Code, _current.Code, StringComparison.OrdinalIgnoreCase)) return;
        _edits[_current.Code] = Current();
        _current = next;
        if (_edits.TryGetValue(next.Code, out var pending))
        {
            BuildRows(ProfilingCorrespondence.MergeUnitSettings(pending, next));
            return;
        }
        try
        {
            BuildRows(await ProfilingCorrespondenceStore.LoadUnitsAsync(_session.Store, next));
        }
        catch
        {
            BuildRows(ProfilingCorrespondence.DefaultUnitSettings(next));
        }
    }

    public string CurrentQualificationCode => _current.Code;

    private void RestoreDefaults()
    {
        var prompt = _current.IsUee30820
            ? "Restore the built-in improvement text for all units and tick every unit? Your edits will be replaced."
            : "Tick every unit and clear the improvement text for " + _current.Code + "? Your edits will be replaced.";
        if (MessageBox.Show(this, prompt, "Profiling Units", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            return;
        BuildRows(ProfilingCorrespondence.DefaultUnitSettings(_current));
    }

    public IReadOnlyList<ProfilingUnitSetting> Current() =>
        _rows.Select(r => new ProfilingUnitSetting(r.Code, r.Include.Checked, r.Text.Text)).ToList();

    /// <summary>Saves only after the stored values have loaded, so an early Save cannot overwrite them with defaults.</summary>
    public async Task SaveAsync()
    {
        if (!_loaded) return;
        _edits[_current.Code] = Current();
        foreach (var pair in _edits)
        {
            var q = _qualifications.FirstOrDefault(x => string.Equals(x.Code, pair.Key, StringComparison.OrdinalIgnoreCase));
            if (q is null) continue;
            await ProfilingCorrespondenceStore.SaveUnitsAsync(_session.Store, q, pair.Value);
        }
    }
}
