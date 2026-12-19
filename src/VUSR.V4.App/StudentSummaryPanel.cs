using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>14 Dec 2026 (Frank, Mockup A approved): the right column of the full-width Student Reporting page. Three read-only boxes:
/// Student units and profiling (ticks, Experience and Demonstration, units requiring improvement in red),
/// Why the profiling alert shows, and Attendance and cards. It scales itself (ISelfScaling): every box, gap and font is its 100% value
/// times the page's scale, laid out again whenever its size or the scale changes, so a live scaling change gives a fresh start's layout.
/// Colours are fixed (the Student Reporting page keeps its own light palette in both Hub themes).</summary>
internal sealed class StudentSummaryPanel : Panel, ISelfScaling
{
    internal static readonly Color Border = Color.FromArgb(154, 166, 180), Title = Color.FromArgb(0, 60, 113), Muted = Color.FromArgb(85, 85, 85),
        Tick = Color.FromArgb(11, 110, 79), Bad = Color.FromArgb(192, 0, 0), BadText = Color.FromArgb(138, 28, 36), BadBack = Color.FromArgb(253, 231, 233),
        RowBad = Color.FromArgb(255, 245, 245), Score = Color.FromArgb(255, 254, 204), Head = Color.FromArgb(238, 243, 248), BarBack = Color.FromArgb(230, 235, 240);

    double _k = 1;
    readonly Card _units = new() { Name = "SrSummaryUnitsBox" }, _why = new() { Name = "SrSummaryWhy" }, _att = new() { Name = "SrSummaryAttendance" };
    readonly Label _unitsTitle = Lbl(StudentReportingSummary.UnitsTitle, Title), _unitsSub = Lbl(StudentReportingSummary.UnitsSubtitle, Muted);
    readonly Label _ticked = Lbl("", Color.Black), _improve = Lbl("", Bad), _footer = Lbl(StudentReportingSummary.UnitsFooter, Muted, wrap: true);
    readonly Bar _bar = new();
    readonly DataGridView _grid = new()
    {
        Name = "SrSummaryUnits", ReadOnly = true, AllowUserToAddRows = false, AllowUserToDeleteRows = false, AllowUserToResizeRows = false, AllowUserToResizeColumns = false,
        RowHeadersVisible = false, BorderStyle = BorderStyle.None, CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal, BackgroundColor = Color.White,
        GridColor = Color.FromArgb(230, 235, 240), EnableHeadersVisualStyles = false, ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
        AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None, SelectionMode = DataGridViewSelectionMode.FullRowSelect, MultiSelect = false, StandardTab = true,
        ScrollBars = ScrollBars.Vertical, TabStop = false
    };
    readonly Label _whyTitle = Lbl(StudentReportingSummary.WhyTitle, Title), _whyBody = Lbl("", Color.Black, wrap: true);
    readonly Label _attTitle = Lbl(StudentReportingSummary.AttendanceTitle, Title);
    readonly List<(Label Key, Label Value)> _attRows = new();
    StudentReportingSummary.AlertReason _reason = new(false, "", []);
    IReadOnlyList<StudentReportingSummary.UnitRow> _rows = [];
    string _signature = "";

    /// <summary>The last layout, in pixels (the DPI checks and the tests read it).</summary>
    internal StudentSummaryLayout.Plan LastPlan { get; private set; }

    public StudentSummaryPanel()
    {
        Name = "SrSummary";
        BackColor = Color.Transparent;
        DoubleBuffered = true;
        Visible = false;
        _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Done", HeaderText = "Done", SortMode = DataGridViewColumnSortMode.NotSortable });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Unit", HeaderText = "Unit", SortMode = DataGridViewColumnSortMode.NotSortable, AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Experience", HeaderText = "Experience", SortMode = DataGridViewColumnSortMode.NotSortable });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Demonstration", HeaderText = "Demonstration", SortMode = DataGridViewColumnSortMode.NotSortable });
        foreach (DataGridViewColumn c in _grid.Columns) c.DefaultCellStyle.Alignment = c.Name == "Unit" ? DataGridViewContentAlignment.MiddleLeft : DataGridViewContentAlignment.MiddleCenter;
        _grid.ColumnHeadersDefaultCellStyle.BackColor = Head;
        _grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(51, 71, 91);
        _grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = Head;
        _grid.DefaultCellStyle.SelectionBackColor = Color.White;   // read only: no selection colour
        _grid.DefaultCellStyle.SelectionForeColor = Color.Black;
        _grid.CellPainting += PaintUnitCell;
        _grid.SelectionChanged += (_, _) => _grid.ClearSelection();
        _units.Controls.AddRange(new Control[] { _unitsTitle, _unitsSub, _ticked, _bar, _improve, _grid, _footer });
        _why.Controls.AddRange(new Control[] { _whyTitle, _whyBody });
        _whyBody.BackColor = RowBad;
        _whyBody.Paint += (_, e) => { using var b = new SolidBrush(Bad); e.Graphics.FillRectangle(b, 0, 0, Math.Max(2, S(3)), _whyBody.Height); };
        _att.Controls.Add(_attTitle);
        Controls.AddRange(new Control[] { _units, _why, _att });
        ApplyFonts();
    }

    static Label Lbl(string text, Color color, bool wrap = false) => new() { Text = text, ForeColor = color, AutoSize = false, BackColor = Color.Transparent, UseMnemonic = false, AutoEllipsis = !wrap };

    int S(double v) => (int)Math.Round(v * _k, MidpointRounding.AwayFromZero);
    static Font FontAt(double k, float pt, FontStyle style = FontStyle.Regular, string family = "Segoe UI") => new(family, DpiScaleTracker<Control>.FontPixels(pt, k), style, GraphicsUnit.Pixel);
    Font F(float pt, FontStyle style = FontStyle.Regular, string family = "Segoe UI") => FontAt(_k, pt, style, family);

    // ---- 14 Dec 2026 (Frank approved fit-right): the right column is as wide as the longest unit code and name needs --------------------------
    IReadOnlyList<(string Code, string Title)> _fitUnits = Qualifications.Uee30820.Units.Select(u => (u.Code, u.Title)).ToList();
    string _fitSignature = "";
    double _fitK; int _fitWidth;

    /// <summary>Raised when the units the column is sized for changed (a student of another qualification, or longer unit names), so the page lays out again.</summary>
    internal event EventHandler? FitChanged;

    /// <summary>The units the right column's width is worked out from: those the list shows (the built-in qualification until a student's list is shown).</summary>
    internal void SetFitUnits(IEnumerable<(string Code, string Title)> units)
    {
        var list = units.ToList();
        var sig = string.Join("|", list.Select(u => u.Code + "\u001f" + u.Title));
        if (sig == _fitSignature) return;
        _fitSignature = sig; _fitUnits = list; _fitWidth = 0;
        FitChanged?.Invoke(this, EventArgs.Empty);
    }

    /// <summary>The right column's width in pixels at scale <paramref name="k"/>: the box padding, the Done column, a Unit column that fits the
    /// longest code (bold) and name as the list draws them, the Experience and Demonstration columns and the scroll bar. Measured with the real font
    /// at the scale, so a unit name added in Settings still fits and a scaling change gives the same width as a fresh start.</summary>
    internal int FitWidthAt(double k)
    {
        if (k <= 0 || double.IsNaN(k)) k = 1;
        if (_fitWidth > 0 && Math.Abs(_fitK - k) < 0.0001) return _fitWidth;
        int S(double v) => (int)Math.Round(v * k, MidpointRounding.AwayFromZero);
        using var regular = FontAt(k, 9f); using var bold = FontAt(k, 9f, FontStyle.Bold);
        var flags = TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding;
        var unit = 0;
        foreach (var (code, title) in _fitUnits)
        {
            var w = S(6) + TextRenderer.MeasureText(code, bold, Size.Empty, flags).Width + S(6) + TextRenderer.MeasureText(title, regular, Size.Empty, flags).Width + S(4) + S(2);
            if (w > unit) unit = w;
        }
        var exp = Math.Max(S(84), TextWidth("Experience", bold) + S(14));
        var dem = Math.Max(S(104), TextWidth("Demonstration", bold) + S(14));
        var scroll = Math.Max(SystemInformation.VerticalScrollBarWidth, S(17));
        _fitK = k;
        return _fitWidth = StudentReportingFit.FitWidth(S(12), S(48), unit, exp, dem, scroll, k);
    }

    /// <summary>The height the three boxes need when the column is <paramref name="width"/> pixels wide and the whole units list shows (the page below the Submit section).</summary>
    internal int PreferredHeight(int width)
    {
        var pad = S(12); var inner = width - 2 * pad;
        var y = UnitsHeader(inner, layout: false);
        var gridH = _grid.ColumnHeadersHeight + Math.Max(_fitUnits.Count, 1) * S(20) + S(2);
        var units = y + gridH + TextHeight(_footer.Text, _footer.Font, inner) + S(6) + S(8);
        return units + S(StudentSummaryLayout.Gap) + WhyHeight(width, pad, layout: false) + S(StudentSummaryLayout.Gap) + AttendanceHeight(width, pad, layout: false);
    }

    public void ScaleChanged(double k)
    {
        if (k <= 0 || double.IsNaN(k)) k = 1;
        if (Math.Abs(k - _k) < 0.0001 && _grid.RowTemplate.Height > 0 && _fontsSet) { PerformLayout(); return; }
        _k = k;
        ApplyFonts();
        PerformLayout();
    }

    bool _fontsSet;
    void ApplyFonts()
    {
        _fontsSet = true;
        foreach (var t in new[] { _unitsTitle, _whyTitle, _attTitle }) t.Font = F(11f, FontStyle.Regular, "Segoe UI Semibold");
        _unitsSub.Font = F(8.25f); _footer.Font = F(8.25f);
        _ticked.Font = F(9.75f, FontStyle.Bold); _improve.Font = F(9.75f, FontStyle.Bold);
        _grid.Font = F(9f);
        _grid.ColumnHeadersDefaultCellStyle.Font = F(9f, FontStyle.Bold);
        _grid.RowTemplate.Height = S(20);
        foreach (DataGridViewRow r in _grid.Rows) r.Height = S(20);
        _grid.ColumnHeadersHeight = Math.Max(4, S(24));
        _whyBody.Font = F(9.75f);
        foreach (var (key, value) in _attRows) { key.Font = F(9.75f); value.Font = F(9.75f, FontStyle.Bold); }
    }

    /// <summary>Shows the student's figures. Rebuilt only when something changed, so the list does not flicker.</summary>
    public void Show(IReadOnlyList<StudentReportingSummary.UnitRow> rows, StudentReportingSummary.AlertReason reason, IReadOnlyList<(string Key, string Value)> attendance)
    {
        var sig = string.Join("|", rows.Select(r => $"{r.Code}{r.Ticked}{r.Experience}{r.Demonstration}{r.Improvement}")) + "#" + reason.Headline + string.Join("/", reason.Lines)
                  + "#" + string.Join("/", attendance.Select(a => a.Key + a.Value));
        Visible = true;
        if (sig == _signature) return;
        _signature = sig;
        _rows = rows; _reason = reason;
        SetFitUnits(rows.Select(r => (r.Code, r.Title)));
        var improvements = rows.Count(r => r.Improvement);
        _ticked.Text = StudentReportingSummary.TickedText(rows);
        _bar.Fraction = StudentReportingSummary.TickedFraction(rows);
        _improve.Text = StudentReportingSummary.ImprovementText(improvements);
        _improve.ForeColor = improvements > 0 ? Bad : Muted;
        _grid.SuspendLayout();
        _grid.Rows.Clear();
        foreach (var r in rows)
        {
            var i = _grid.Rows.Add(r.Ticked ? "✔" : "☐", r.Code + "  " + r.Title, r.Experience, r.Demonstration);
            var row = _grid.Rows[i];
            row.Height = S(20);
            row.Cells[0].Style.ForeColor = r.Ticked ? Tick : Color.FromArgb(153, 153, 153);
            var back = r.Improvement ? RowBad : Color.White;
            row.DefaultCellStyle.BackColor = back; row.DefaultCellStyle.SelectionBackColor = back;
            foreach (var c in new[] { 2, 3 })
            {
                row.Cells[c].Style.BackColor = r.Improvement ? BadBack : back;
                row.Cells[c].Style.SelectionBackColor = row.Cells[c].Style.BackColor;
                row.Cells[c].Style.ForeColor = r.Improvement ? BadText : Color.Black;
                row.Cells[c].Style.SelectionForeColor = row.Cells[c].Style.ForeColor;
            }
            row.Cells[1].ToolTipText = r.Code + " " + r.Title;
        }
        _grid.ResumeLayout();
        _grid.ClearSelection();
        _whyBody.Text = (reason.Headline + Environment.NewLine + string.Join(Environment.NewLine, reason.Lines)).Trim();
        _whyBody.BackColor = reason.Showing ? RowBad : Color.FromArgb(244, 247, 250);
        foreach (var (k, v) in _attRows) { k.Dispose(); v.Dispose(); }
        _attRows.Clear();
        foreach (var (key, value) in attendance)
        {
            var kl = Lbl(key, Muted); var vl = Lbl(value, Color.Black, wrap: true);
            kl.Font = F(9.75f); vl.Font = F(9.75f, FontStyle.Bold);
            _att.Controls.Add(kl); _att.Controls.Add(vl);
            _attRows.Add((kl, vl));
        }
        PerformLayout();
        Invalidate(true);
    }

    public void Clear() { _signature = ""; Visible = false; }

    /// <summary>The unit code in bold, then the title (the mockup's list).</summary>
    void PaintUnitCell(object? sender, DataGridViewCellPaintingEventArgs e)
    {
        if (e.RowIndex < 0 || e.ColumnIndex != 1 || e.RowIndex >= _rows.Count || e.Graphics is null) return;
        var r = _rows[e.RowIndex];
        e.PaintBackground(e.CellBounds, false);
        using var bold = new Font(_grid.Font, FontStyle.Bold);
        var flags = TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine;
        var x = e.CellBounds.X + S(6);
        var codeW = TextRenderer.MeasureText(e.Graphics, r.Code, bold, Size.Empty, flags | TextFormatFlags.NoPadding).Width;
        TextRenderer.DrawText(e.Graphics, r.Code, bold, new Rectangle(x, e.CellBounds.Y, codeW + S(2), e.CellBounds.Height), Color.Black, flags | TextFormatFlags.NoPadding);
        var tx = x + codeW + S(6);
        TextRenderer.DrawText(e.Graphics, r.Title, _grid.Font, new Rectangle(tx, e.CellBounds.Y, Math.Max(0, e.CellBounds.Right - tx - S(4)), e.CellBounds.Height), Color.Black,
            flags | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding);
        e.Handled = true;
    }

    int TextHeight(string text, Font font, int width) =>
        string.IsNullOrEmpty(text) || width <= 0 ? 0 : TextRenderer.MeasureText(text, font, new Size(width, int.MaxValue), TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix | TextFormatFlags.TextBoxControl).Height;
    static int TextWidth(string text, Font font) => TextRenderer.MeasureText(text, font, Size.Empty, TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine).Width;

    protected override void OnLayout(LayoutEventArgs levent)
    {
        base.OnLayout(levent);
        if (Width <= 0 || Height <= 0) return;
        var pad = S(12);
        var whyH = WhyHeight(Width, pad, layout: false);
        var attH = AttendanceHeight(Width, pad, layout: false);
        var plan = StudentSummaryLayout.Arrange(Width, Height, _k, whyH, attH);
        LastPlan = plan;
        SetBox(_units, plan.Units); SetBox(_why, plan.Why); SetBox(_att, plan.Attendance);
        LayoutUnits(plan.Units.W, plan.Units.H, pad);
        WhyHeight(plan.Why.W, pad, layout: true);
        AttendanceHeight(plan.Attendance.W, pad, layout: true);
    }

    static void SetBox(Control c, StudentSummaryLayout.Rect r) => c.Bounds = new Rectangle(r.X, r.Y, r.W, r.H);

    void LayoutUnits(int w, int h, int pad)
    {
        var inner = w - 2 * pad;
        var y = UnitsHeader(inner, layout: true);
        var footH = TextHeight(_footer.Text, _footer.Font, inner);
        var gridH = Math.Max(S(60), h - y - footH - S(6) - S(8));
        _grid.Bounds = new Rectangle(pad, y, inner, gridH);
        _grid.Columns["Done"]!.Width = S(48);
        _grid.Columns["Experience"]!.Width = Math.Max(S(84), TextWidth("Experience", _grid.ColumnHeadersDefaultCellStyle.Font!) + S(14));
        _grid.Columns["Demonstration"]!.Width = Math.Max(S(104), TextWidth("Demonstration", _grid.ColumnHeadersDefaultCellStyle.Font!) + S(14));
        _footer.Bounds = new Rectangle(pad, _grid.Bottom + S(6), inner, footH);
    }

    /// <summary>The title, count, bar and improvement lines at the top of the units box (placed when <paramref name="layout"/>); returns where the list starts.</summary>
    int UnitsHeader(int inner, bool layout)
    {
        var pad = S(12);
        var titleH = TextHeight("Ag", _unitsTitle.Font, 1000);
        var titleW = TextWidth(_unitsTitle.Text, _unitsTitle.Font);
        void Put(Control c, Rectangle r) { if (layout) c.Bounds = r; }
        Put(_unitsTitle, new Rectangle(pad, S(8), Math.Min(inner, titleW), titleH));
        var subW = TextWidth(_unitsSub.Text, _unitsSub.Font);
        var subH = TextHeight("Ag", _unitsSub.Font, 1000);
        int y;
        if (titleW + S(16) + subW <= inner)
        {   // beside the title, right aligned (mockup)
            Put(_unitsSub, new Rectangle(pad + inner - subW, S(8) + titleH - subH - S(1), subW, subH));
            y = S(8) + titleH + S(6);
        }
        else
        {
            Put(_unitsSub, new Rectangle(pad, S(8) + titleH, Math.Min(inner, subW), subH));
            y = S(8) + titleH + subH + S(6);
        }
        var rowH = Math.Max(S(26), TextHeight("Ag", _ticked.Font, 1000));
        var tickW = TextWidth(_ticked.Text, _ticked.Font); var impW = TextWidth(_improve.Text, _improve.Font);
        var gap = S(8); var minBar = S(60);
        if (layout) { _ticked.Bounds = new Rectangle(pad, y, tickW, rowH); _ticked.TextAlign = ContentAlignment.MiddleLeft; _improve.TextAlign = ContentAlignment.MiddleLeft; }
        if (tickW + gap + minBar + gap + impW <= inner)
        {   // one row: count, bar, improvement (14 Dec 2026: the second button is gone, the top row Check Students Units stays)
            if (layout)
            {
                _improve.Bounds = new Rectangle(pad + inner - impW, y, impW, rowH);
                _bar.Bounds = new Rectangle(_ticked.Right + gap, y + (rowH - S(10)) / 2, Math.Max(0, _improve.Left - gap - _ticked.Right - gap), S(10));
            }
            y += rowH + S(6);
        }
        else
        {   // narrow column: count and bar, then improvement on its own line
            if (layout) _bar.Bounds = new Rectangle(_ticked.Right + gap, y + (rowH - S(10)) / 2, Math.Max(0, pad + inner - _ticked.Right - gap), S(10));
            y += rowH + S(4);
            if (layout) _improve.Bounds = new Rectangle(pad, y, Math.Min(inner, impW), rowH);
            y += rowH + S(6);
        }
        return y;
    }

    int WhyHeight(int w, int pad, bool layout)
    {
        var inner = Math.Max(1, w - 2 * pad);
        var titleH = TextHeight("Ag", _whyTitle.Font, 1000);
        var bodyPad = S(9);
        var bodyH = TextHeight(_whyBody.Text, _whyBody.Font, inner - bodyPad - S(6)) + S(10);
        if (layout)
        {
            _whyTitle.Bounds = new Rectangle(pad, S(8), inner, titleH);
            _whyBody.Padding = new Padding(bodyPad, S(5), S(6), S(5));
            _whyBody.Bounds = new Rectangle(pad, S(8) + titleH + S(6), inner, bodyH);
        }
        return S(8) + titleH + S(6) + bodyH + S(10);
    }

    int AttendanceHeight(int w, int pad, bool layout)
    {
        var inner = Math.Max(1, w - 2 * pad);
        var titleH = TextHeight("Ag", _attTitle.Font, 1000);
        var keyW = _attRows.Count == 0 ? 0 : _attRows.Max(r => TextWidth(r.Key.Text, r.Key.Font));
        var gap = S(12);
        var valueW = Math.Max(S(40), inner - keyW - gap);
        var y = S(8) + titleH + S(6);
        if (layout) _attTitle.Bounds = new Rectangle(pad, S(8), inner, titleH);
        foreach (var (key, value) in _attRows)
        {
            var hv = Math.Max(TextHeight(value.Text, value.Font, valueW), TextHeight("Ag", key.Font, 1000));
            if (layout)
            {
                key.Bounds = new Rectangle(pad, y, keyW, TextHeight("Ag", key.Font, 1000));
                value.Bounds = new Rectangle(pad + keyW + gap, y, valueW, hv);
            }
            y += hv + S(3);
        }
        return y + S(8);
    }

    /// <summary>A white box with a thin border (the mockup's cards).</summary>
    sealed class Card : Panel
    {
        public Card() { BackColor = Color.White; DoubleBuffered = true; }
        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            using var p = new Pen(Border);
            e.Graphics.DrawRectangle(p, 0, 0, Width - 1, Height - 1);
        }
    }

    /// <summary>The ticked units progress bar.</summary>
    sealed class Bar : Control
    {
        double _f;
        public Bar() { SetStyle(ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint, true); TabStop = false; }
        public double Fraction { get => _f; set { _f = Math.Clamp(value, 0, 1); Invalidate(); } }
        protected override void OnPaint(PaintEventArgs e)
        {
            using var back = new SolidBrush(BarBack); using var fill = new SolidBrush(Tick);
            e.Graphics.FillRectangle(back, ClientRectangle);
            e.Graphics.FillRectangle(fill, 0, 0, (int)Math.Round(Width * _f), Height);
        }
    }
}
