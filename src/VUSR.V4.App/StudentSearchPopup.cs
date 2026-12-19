using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>14 Dec 2026 (Mockup A): the pick list under the Search student box, and the small message ("No student was found ...", "Type at least
/// 2 characters ...") that takes its place. The box passes Up, Down, Enter and Esc to <see cref="Move"/>, <see cref="Chosen"/> and <see cref="HidePopup"/>.
/// Every size is its 100% design value x the page's scale (<see cref="StudentSearchLayout"/>); colours are fixed light ones like the rest of Student
/// Reporting, in both Hub themes.
/// <para>19 Dec 2026 (Frank: clicking a student in the list did not select it): the list is no longer a separate drop-down window
/// (<see cref="ToolStripDropDown"/>). It is a child control placed on top of the page inside the main window, so clicking it never activates or
/// deactivates a window and never moves the keyboard focus away from the search box. One click on a row selects that student.</para></summary>
internal sealed class StudentSearchPopup : Panel, IMessageFilter
{
    static readonly Color Border = Color.FromArgb(154, 166, 180), HeadBack = Color.FromArgb(238, 243, 248), HeadText = Color.FromArgb(51, 71, 91),
        Muted = Color.FromArgb(85, 85, 85), Pick = Color.FromArgb(221, 235, 247), FooterBack = Color.FromArgb(248, 250, 252);

    readonly ListBody _body = new();
    Control? _anchor;
    Control? _hostPage;
    bool _filterAdded;

    public StudentSearchPopup()
    {
        Padding = Padding.Empty;
        Margin = Padding.Empty;
        BorderStyle = BorderStyle.None;
        BackColor = Color.White;
        TabStop = false;
        Visible = false;
        SetStyle(ControlStyles.Selectable, false);
        Name = "SrSearchPicklistHost";
        _body.Location = Point.Empty;
        Controls.Add(_body);
        _body.Chosen += hit => Chosen?.Invoke(hit);
    }

    /// <summary>The student the user picked (mouse click or Enter).</summary>
    public event Action<StudentSearch.Hit>? Chosen;

    /// <summary>The list as laid out (the DPI checks and the tests read it).</summary>
    internal StudentSearchLayout.Plan LastPlan => _body.Plan;
    internal Size BodySize => _body.Size;
    internal bool ShowingList { get; private set; }
    internal StudentSearch.Hit? Selected => _body.SelectedHit;
    internal int SelectedIndex => _body.SelectedIndex;
    internal bool Open => Visible && ShowingList;

    /// <summary>True while the mouse pointer is over the open list (screen pixels).</summary>
    internal bool MouseIsOver => Visible && IsHandleCreated && RectangleToScreen(ClientRectangle).Contains(Cursor.Position);

    /// <summary>The page that holds the list: the scrolling Student Reporting page above the search box (so the list is not clipped by Teacher Home
    /// and scrolls with the page), else the search box's own parent.</summary>
    static Control? HostFor(Control anchor)
    {
        for (Control? p = anchor.Parent; p is not null; p = p.Parent)
            if (p is ScrollableControl { AutoScroll: true }) return p;
        return anchor.Parent;
    }

    /// <summary>Shows the matches under <paramref name="anchor"/>, the first row picked.</summary>
    public void ShowList(Control anchor, StudentSearch.Result result, double k)
    {
        ShowingList = true;
        var work = Screen.FromControl(anchor).WorkingArea;
        var room = Math.Max(work.Bottom - anchor.PointToScreen(new Point(0, anchor.Height)).Y, anchor.PointToScreen(Point.Empty).Y - work.Top) - (int)Math.Round(8 * k);
        _body.SetList(result, k, Math.Max(1, work.Width - (int)Math.Round(16 * k)), Math.Max(1, room));
        Position(anchor, _body.Size, k);
    }

    /// <summary>Shows a one line message under <paramref name="anchor"/>: red for "No student was found", amber for the 2 character rule.</summary>
    public void ShowTip(Control anchor, string text, bool problem, double k)
    {
        ShowingList = false;
        var work = Screen.FromControl(anchor).WorkingArea;
        _body.SetTip(text, problem, k, Math.Max(1, work.Width - (int)Math.Round(16 * k)));
        Position(anchor, _body.Size, k);
    }

    void Position(Control anchor, Size size, double k)
    {
        var host = HostFor(anchor);
        if (host is null || host.IsDisposed) return;
        _anchor = anchor;
        if (!ReferenceEquals(_hostPage, host))
        {
            _hostPage?.Controls.Remove(this);
            _hostPage = host;
        }
        if (Parent != host) host.Controls.Add(this);

        _body.Size = size;
        Size = size;
        // anchor rectangle in the host's client coordinates (scrolling already included in PointToScreen/PointToClient)
        var topLeft = host.PointToClient(anchor.PointToScreen(Point.Empty));
        var gap = (int)Math.Round(2 * k);
        var x = topLeft.X;
        var y = topLeft.Y + anchor.Height + gap;
        var area = host.ClientRectangle;
        if (x + size.Width > area.Right) x = Math.Max(area.Left, area.Right - size.Width);
        if (x < area.Left) x = area.Left;
        if (y + size.Height > area.Bottom && topLeft.Y - gap - size.Height >= area.Top) y = topLeft.Y - gap - size.Height;   // above the box
        Location = new Point(x, y);
        Visible = true;
        BringToFront();
        if (!_filterAdded) { Application.AddMessageFilter(this); _filterAdded = true; }
    }

    /// <summary>Moves the pick by <paramref name="step"/> rows (-1 up, 1 down), staying inside the list.</summary>
    public void Move(int step) => _body.Move(step);

    /// <summary>Opens the picked row. False when no list is showing.</summary>
    public bool ChooseSelected()
    {
        if (!Open || _body.SelectedHit is not { } hit) return false;
        Chosen?.Invoke(hit);
        return true;
    }

    public void HidePopup()
    {
        if (Visible) Visible = false;
        ShowingList = false;
        if (_filterAdded) { Application.RemoveMessageFilter(this); _filterAdded = false; }
    }

    const int WmLButtonDown = 0x0201, WmRButtonDown = 0x0204, WmMButtonDown = 0x0207, WmNCLButtonDown = 0x00A1;

    /// <summary>A mouse press anywhere outside the open list and outside the search box closes the list (a drop-down window used to do this itself).</summary>
    public bool PreFilterMessage(ref Message m)
    {
        if (!Visible) return false;
        if (m.Msg is not (WmLButtonDown or WmRButtonDown or WmMButtonDown or WmNCLButtonDown)) return false;
        var target = Control.FromChildHandle(m.HWnd) ?? Control.FromHandle(m.HWnd);
        if (target is not null && (target == this || Contains(target) || target == _anchor)) return false;
        if (MouseIsOver) return false;
        if (_anchor is { IsHandleCreated: true } a && a.RectangleToScreen(a.ClientRectangle).Contains(Cursor.Position)) return false;
        HidePopup();
        return false;
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing && _filterAdded) { Application.RemoveMessageFilter(this); _filterAdded = false; }
        base.Dispose(disposing);
    }

    /// <summary>The drawn list or message.</summary>
    sealed class ListBody : Control
    {
        StudentSearch.Result _result = StudentSearch.Result.Short("");
        StudentSearchLayout.Plan _plan;
        double _k = 1;
        string _tip = ""; bool _problem, _isTip;
        Font _font = SystemFonts.DefaultFont, _bold = SystemFonts.DefaultFont, _small = SystemFonts.DefaultFont;
        int _top;   // the first row shown (the list scrolls when the screen has no room for every row)
        public int SelectedIndex { get; private set; } = -1;
        public StudentSearch.Hit? SelectedHit => !_isTip && SelectedIndex >= 0 && SelectedIndex < _result.Hits.Count ? _result.Hits[SelectedIndex] : null;
        public StudentSearchLayout.Plan Plan => _plan;
        public event Action<StudentSearch.Hit>? Chosen;

        public ListBody()
        {
            SetStyle(ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint, true);
            SetStyle(ControlStyles.Selectable, false);
            TabStop = false;
            BackColor = Color.White;
            Name = "SrSearchPicklist";
        }

        static Font Px(string family, double pt, double k, FontStyle style = FontStyle.Regular) =>
            new(family, DpiScaleTracker<Control>.FontPixels(pt, k), style, GraphicsUnit.Pixel);

        void SetFonts(double k)
        {
            _k = k;
            _font.Dispose(); _bold.Dispose(); _small.Dispose();
            _font = Px("Segoe UI", 9, k); _bold = Px("Segoe UI", 9, k, FontStyle.Bold); _small = Px("Segoe UI", 8.25, k);
        }

        const TextFormatFlags Cell = TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding;
        const TextFormatFlags Wrap = TextFormatFlags.Left | TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding;

        static int TextW(string t, Font f) => TextRenderer.MeasureText(t, f, Size.Empty, TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding).Width;

        public void SetList(StudentSearch.Result result, double k, int maxWidth, int maxHeight)
        {
            _isTip = false; _result = result; SetFonts(k);
            var needs = new int[4];
            string[] heads = ["Student ID", "Name", "Email", "Block group"];
            for (var i = 0; i < 4; i++) needs[i] = TextW(heads[i], _bold);
            foreach (var h in result.Hits)
            {
                needs[0] = Math.Max(needs[0], TextW(h.StudentId, _font)); needs[1] = Math.Max(needs[1], TextW(h.Name, _font));
                needs[2] = Math.Max(needs[2], TextW(h.Email, _font)); needs[3] = Math.Max(needs[3], TextW(h.BlockGroupCode, _font));
            }
            var footer = StudentSearch.FooterText(result);
            _plan = StudentSearchLayout.Arrange(k, result.Hits.Count, needs, maxWidth,
                w => TextRenderer.MeasureText(footer, _small, new Size(w, int.MaxValue), Wrap).Height, maxHeight);
            _top = 0;
            SelectedIndex = result.Hits.Count > 0 ? 0 : -1;
            Size = new Size(_plan.Width, _plan.Height);
            Invalidate();
        }

        public void SetTip(string text, bool problem, double k, int maxWidth)
        {
            _isTip = true; _tip = text; _problem = problem; SetFonts(k);
            var pad = (int)Math.Round(10 * k); var vpad = (int)Math.Round(6 * k);
            var w = Math.Min(maxWidth, TextW(text, _font) + 2 * pad + 2);
            var h = TextRenderer.MeasureText(text, _font, new Size(Math.Max(1, w - 2 * pad - 2), int.MaxValue), Wrap).Height + 2 * vpad + 2;
            Size = new Size(w, h);
            SelectedIndex = -1;
            Invalidate();
        }

        public void Move(int step)
        {
            if (_isTip || _result.Hits.Count == 0) return;
            SelectedIndex = Math.Clamp(SelectedIndex + step, 0, _result.Hits.Count - 1);
            KeepSelectionShown();
            Invalidate();
        }

        int RowAt(int y)
        {
            var top = 1 + _plan.HeaderH;
            if (y < top) return -1;
            var i = (y - top) / Math.Max(1, _plan.RowH);
            return i < _plan.VisibleRows && _top + i < _result.Hits.Count ? _top + i : -1;
        }

        void KeepSelectionShown()
        {
            if (SelectedIndex < _top) _top = SelectedIndex;
            else if (SelectedIndex >= _top + _plan.VisibleRows) _top = SelectedIndex - _plan.VisibleRows + 1;
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            if (_isTip || _plan.VisibleRows >= _result.Hits.Count) return;
            _top = Math.Clamp(_top + (e.Delta > 0 ? -1 : 1) * 2, 0, _result.Hits.Count - _plan.VisibleRows);
            Invalidate();
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (_isTip) return;
            var i = RowAt(e.Y);
            if (i >= 0 && i != SelectedIndex) { SelectedIndex = i; Invalidate(); }
        }

        // The row is chosen on mouse down, so one click selects straight away; the mouse up that follows must not choose again.
        bool _chosenOnDown;

        void ChooseAt(int y)
        {
            var i = RowAt(y);
            if (i < 0) return;
            SelectedIndex = i;
            Chosen?.Invoke(_result.Hits[i]);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            _chosenOnDown = false;
            if (_isTip || e.Button != MouseButtons.Left) return;
            if (RowAt(e.Y) < 0) return;
            _chosenOnDown = true;
            ChooseAt(e.Y);
        }

        protected override void OnMouseClick(MouseEventArgs e)
        {
            base.OnMouseClick(e);
            var done = _chosenOnDown;
            _chosenOnDown = false;
            if (done || _isTip || e.Button != MouseButtons.Left) return;
            ChooseAt(e.Y);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            if (_isTip) { PaintTip(g); return; }
            using var border = new Pen(Border);
            var p = _plan;
            using (var b = new SolidBrush(HeadBack)) g.FillRectangle(b, 1, 1, Width - 2, p.HeaderH);
            var cell = (int)Math.Round(8 * _k);
            var xs = new int[5]; xs[0] = 1 + p.Pad;
            for (var i = 0; i < 4; i++) xs[i + 1] = xs[i] + p.Cols[i];
            string[] heads = ["Student ID", "Name", "Email", "Block group"];
            for (var i = 0; i < 4; i++)
                TextRenderer.DrawText(g, heads[i], _bold, new Rectangle(xs[i] + cell, 1, p.Cols[i] - cell, p.HeaderH), HeadText, Cell);
            for (var n = 0; n < p.VisibleRows && _top + n < _result.Hits.Count; n++)
            {
                var r = _top + n;
                var y = 1 + p.HeaderH + n * p.RowH;
                if (r == SelectedIndex) using (var b = new SolidBrush(Pick)) g.FillRectangle(b, 1, y, Width - 2, p.RowH);
                var h = _result.Hits[r];
                string[] vals = [h.StudentId, h.Name, h.Email, h.BlockGroupCode];
                for (var i = 0; i < 4; i++)
                    TextRenderer.DrawText(g, vals[i], _font, new Rectangle(xs[i] + cell, y, p.Cols[i] - cell, p.RowH), Color.Black, Cell);
            }
            var fy = 1 + p.HeaderH + p.VisibleRows * p.RowH;
            using (var b = new SolidBrush(FooterBack)) g.FillRectangle(b, 1, fy, Width - 2, Height - 1 - fy);
            using (var line = new Pen(Color.FromArgb(230, 235, 240))) g.DrawLine(line, 1, fy, Width - 2, fy);
            var fpad = (int)Math.Round(StudentSearchLayout.FooterPad * _k);
            TextRenderer.DrawText(g, StudentSearch.FooterText(_result), _small, new Rectangle(1 + p.Pad, fy + fpad, Width - 2 - 2 * p.Pad, Height - 1 - fy - fpad), Muted, Wrap);
            g.DrawRectangle(border, 0, 0, Width - 1, Height - 1);
        }

        void PaintTip(Graphics g)
        {
            var back = _problem ? Color.FromArgb(253, 231, 233) : Color.FromArgb(255, 248, 204);
            var edge = _problem ? Color.FromArgb(192, 0, 0) : Color.FromArgb(200, 170, 60);
            var text = _problem ? Color.FromArgb(138, 28, 36) : Color.FromArgb(90, 70, 0);
            using (var b = new SolidBrush(back)) g.FillRectangle(b, ClientRectangle);
            using (var p = new Pen(edge)) g.DrawRectangle(p, 0, 0, Width - 1, Height - 1);
            var pad = (int)Math.Round(10 * _k); var vpad = (int)Math.Round(6 * _k);
            TextRenderer.DrawText(g, _tip, _font, new Rectangle(1 + pad, 1 + vpad, Width - 2 - 2 * pad, Height - 2 - 2 * vpad), text, Wrap);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { _font.Dispose(); _bold.Dispose(); _small.Dispose(); }
            base.Dispose(disposing);
        }
    }
}
