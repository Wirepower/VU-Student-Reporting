using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>3.0.0 rebuild item 2 (Frank, 22 Nov 2026): Student Units shows inside the Student Reporting page in place of the main page
/// content, not as a pop-up. The original form is hosted as a child (no title bar). Close goes back to the main page, which keeps its search
/// and selected student.
/// 4.0.0 (Frank, 6 Dec 2026 9:19am): the report is not zoomed down to fit. The form is scaled by SrDpi like every other Student Reporting
/// screen (its 100% layout times the Windows scaling).
/// 4.0.0 (Frank, 6 Dec 2026 1:18pm, top and bottom cut off with no scroll bar on a 1024 x 603 window): this host no longer relies on Windows
/// Forms AutoScroll. It finds the part of itself that is really on screen (<see cref="VisibleClientRect"/>, inside every parent window up
/// to the Hub window), draws the report and its own two scroll bars inside that part only (<see cref="StudentUnitsViewport"/>), starts the
/// report at the top, centres it across only when it fits, and scrolls exactly as far as the report is bigger than the visible part.</summary>
internal sealed class StudentUnitsInlineHost : Panel, ISelfScaling
{
    private readonly StudentUnitsForm _form;
    private readonly Panel _view = new() { Name = "StudentUnitsView", Margin = Padding.Empty, Padding = Padding.Empty };
    private readonly VScrollBar _vbar = new() { Name = "StudentUnitsVScroll", Visible = false, TabStop = false };
    private readonly HScrollBar _hbar = new() { Name = "StudentUnitsHScroll", Visible = false, TabStop = false };
    private readonly System.Windows.Forms.Timer _watch = new() { Interval = 300 };
    private bool _fitting, _pageScroll;
    private ScrollableControl? _page;
    private Rectangle _lastVisible;
    private int _sx, _sy;
    private double _spread = 1.0;   // 6.0.0 full width: page width over design width (see StudentUnitsSpread)

    public StudentUnitsForm Form => _form;
    public StudentUnitsInlineFit.Fit? Current { get; private set; }
    /// <summary>The last layout (for the layout probe and tests).</summary>
    public StudentUnitsViewportPlan? Plan { get; private set; }

    public StudentUnitsInlineHost(StudentUnitsForm form)
    {
        _form = form;
        Name = "StudentUnitsInline";
        AccessibleName = "Student Units";
        Dock = DockStyle.Fill;
        AutoScroll = false;
        BackColor = form.BackColor;
        _view.BackColor = form.BackColor;
        form.AutoScaleMode = AutoScaleMode.None;
        SrDpi.Manage(form);
        form.AutoScroll = false;
        form.TopLevel = false;
        form.RemoveSizeLimit();   // 3:04pm: Windows cut the form to the screen's size, so the buttons below it were never drawn
        form.FormBorderStyle = FormBorderStyle.None;
        form.ShowInTaskbar = false;
        form.StartPosition = FormStartPosition.Manual;
        form.Dock = DockStyle.None;
        Controls.Add(_view);
        Controls.Add(_vbar);
        Controls.Add(_hbar);
        _vbar.Scroll += (_, e) => { _sy = e.NewValue; Refit(); };
        _hbar.Scroll += (_, e) => { _sx = e.NewValue; Refit(); };
        _vbar.ValueChanged += (_, _) => { if (!_fitting && _vbar.Value != _sy) { _sy = _vbar.Value; Refit(); } };
        _hbar.ValueChanged += (_, _) => { if (!_fitting && _hbar.Value != _sx) { _sx = _hbar.Value; Refit(); } };
        form.Shown += (_, _) => Refit();
        Resize += (_, _) => Refit();
        form.Resize += (_, _) => { if (!_fitting) Refit(); };
        form.DpiChangedAfterParent += (_, _) => { if (IsHandleCreated) BeginInvoke(Refit); };
        DpiChangedAfterParent += (_, _) => { if (IsHandleCreated) BeginInvoke(Refit); };
        // The Hub window can be moved, resized or partly covered by its own layout without this panel changing size: check the visible part.
        _watch.Tick += (_, _) => { if (IsHandleCreated && Visible && (VisibleClientRect() != _lastVisible || ContentBottom(_form) + 8 > _form.Height || SpreadStale())) Refit(); };   // also when later rows (data loaded, DPI changed) make the report taller
        // Mouse-wheel over any control on the report (a text box, a list, a tick) scrolls the report.
        HookWheel(form);
    }

    public void ScaleChanged(double k) { if (IsHandleCreated) BeginInvoke(Refit); else Refit(); }

    /// <summary>Stops the Student Reporting page from scrolling around this host. Only this host scrolls, for as long as the report is shown.</summary>
    public void AttachTo(ScrollableControl page)
    {
        _page = page;
        _pageScroll = page.AutoScroll;
        page.AutoScroll = false;
        page.AutoScrollMinSize = Size.Empty;
    }

    public void Detach()
    {
        _watch.Stop();
        if (_page is null) return;
        _page.AutoScroll = _pageScroll;
        _page = null;
    }

    public void Start()
    {
        if (_form.Parent != _view) _view.Controls.Add(_form);
        _form.Show();
        Refit();
        BeginInvoke(Refit);
        _watch.Start();
    }

    protected override void Dispose(bool disposing) { if (disposing) _watch.Dispose(); base.Dispose(disposing); }

    /// <summary>The part of this panel's client area that is really on screen: its client rectangle intersected with the client area of every
    /// parent window (the hosted Student Reporting window, the WPF host and the Hub window itself), in this panel's client pixels.</summary>
    internal Rectangle VisibleClientRect()
    {
        if (!IsHandleCreated) return ClientRectangle;
        var screen = RectangleToScreen(ClientRectangle);
        var h = Handle;
        while (true)
        {
            var parent = GetAncestor(h, GA_PARENT);
            if (parent == IntPtr.Zero || parent == GetDesktopWindow()) break;
            if (GetClientRect(parent, out var rc))
            {
                var tl = new POINT { X = 0, Y = 0 };
                ClientToScreen(parent, ref tl);
                screen.Intersect(new Rectangle(tl.X, tl.Y, rc.Right - rc.Left, rc.Bottom - rc.Top));
            }
            h = parent;
        }
        if (screen.Width <= 0 || screen.Height <= 0) return Rectangle.Empty;
        return RectangleToClient(screen);
    }

    public void Refit()
    {
        if (_fitting || Width <= 0 || Height <= 0 || IsDisposed || _form.IsDisposed) return;
        _fitting = true;
        try
        {
            var dpi = SrDpi.ScaleOf(_form);
            // Live bottom of every control, after scaling and after later rows (Letter, Generate, Email Apptrain) have been placed.
            var bottom = ContentBottom(_form) + 8;
            var designH = Math.Max((int)Math.Round(bottom / dpi, MidpointRounding.AwayFromZero), 1);
            var place = StudentUnitsInlineFit.PlaceForm(ClientSize.Width, ClientSize.Height, dpi, designH, designH);
            Current = place.Fit;
            var w = Math.Max(place.Form.W, 1);
            var h = Math.Max(place.Form.H, bottom);
            var visible = VisibleClientRect();
            _lastVisible = visible;
            var plan = StudentUnitsViewport.Plan(new PxRect(0, 0, ClientSize.Width, ClientSize.Height), new PxRect(visible.X, visible.Y, visible.Width, visible.Height),
                w, h, _sx, _sy, SystemInformation.VerticalScrollBarWidth, SystemInformation.HorizontalScrollBarHeight);
            // 6.0.0 full width: when the report fits across the visible part, the form takes the whole width. Centred rows and Close
            // spread with the page. Each unit column stays left-aligned (the tick, Experience % and Demonstration % keep their design gaps)
            // and the right-hand column moves across only while its labels stay on the page. Narrower than the design, it scrolls sideways.
            if (plan.MaxScrollX == 0 && plan.View.W > w)
            {
                w = plan.View.W;
                plan = StudentUnitsViewport.Plan(new PxRect(0, 0, ClientSize.Width, ClientSize.Height), new PxRect(visible.X, visible.Y, visible.Width, visible.Height),
                    w, h, _sx, _sy, SystemInformation.VerticalScrollBarWidth, SystemInformation.HorizontalScrollBarHeight);
            }
            _spread = plan.MaxScrollX == 0 ? StudentUnitsSpread.Factor(plan.Form.W, dpi) : 1.0;
            Plan = plan;
            _sx = plan.ScrollX; _sy = plan.ScrollY;
            SuspendLayout();
            _view.Bounds = new Rectangle(plan.View.X, plan.View.Y, plan.View.W, plan.View.H);
            _form.Bounds = new Rectangle(plan.Form.X, plan.Form.Y, plan.Form.W, plan.Form.H);
            if (_form.Height < plan.Form.H || _form.Width < plan.Form.W) { _form.RemoveSizeLimit(); _form.Bounds = new Rectangle(plan.Form.X, plan.Form.Y, plan.Form.W, plan.Form.H); }   // a limit from Windows: lift it and place again
            SpreadControls();
            Bar(_vbar, plan.VBar, plan.MaxScrollY, plan.View.H, plan.ScrollY);
            Bar(_hbar, plan.HBar, plan.MaxScrollX, plan.View.W, plan.ScrollX);
            ResumeLayout();
        }
        finally { _fitting = false; }
    }

    /// <summary>Puts every top level control of the report at its spread place (its design place at factor 1). Moves are not recorded as new 100% places.</summary>
    void SpreadControls()
    {
        var (shift, k) = ColumnShift();
        SrDpi.Silently(_form, () =>
        {
            foreach (Control c in _form.Controls)
            {
                if (c.Dock != DockStyle.None || SrDpi.DesignBoxOf(c) is not { } d) continue;
                var left = StudentUnitsSpread.Left(d.X, c.Width, k, _spread, shift);
                if (c.Left != left) c.Left = left;
            }
        });
        _form.AlignAddressAndTeacher();   // 19 Dec 2026: address box and Authorized Teacher row centred as a group
    }

    /// <summary>True when a control has moved off its spread place (a bottom row control placed by the form itself).</summary>
    bool SpreadStale()
    {
        var (shift, k) = ColumnShift();
        if (!_form.AddressAndTeacherAligned()) return true;
        foreach (Control c in _form.Controls)
            if (!_form.IsAddressOrTeacherControl(c) && c.Dock == DockStyle.None && SrDpi.DesignBoxOf(c) is { } d && c.Left != StudentUnitsSpread.Left(d.X, c.Width, k, _spread, shift)) return true;
        return false;
    }

    /// <summary>The right-hand unit column's shift for the form's current width, and the scale those edges were measured at.
    /// Edges are the design left times the scale plus the control's current width, so a long tick limits the shift and a short one does not sit further across.</summary>
    (int Shift, double Dpi) ColumnShift()
    {
        var k = SrDpi.ScaleOf(_form);
        if (k <= 0 || double.IsNaN(k)) k = 1;
        var leftExtent = 0;
        var rightExtent = 0;
        foreach (Control c in _form.Controls)
        {
            if (c.Dock != DockStyle.None || SrDpi.DesignBoxOf(c) is not { } d) continue;
            var edge = (int)Math.Round(d.X * k, MidpointRounding.AwayFromZero) + Math.Max(0, c.Width);
            if (StudentUnitsSpread.IsLeftColumn(d.X)) leftExtent = Math.Max(leftExtent, edge);
            else if (StudentUnitsSpread.IsRightColumn(d.X)) rightExtent = Math.Max(rightExtent, edge);
        }
        return (StudentUnitsSpread.RightShift(_form.ClientSize.Width, k, _spread, rightExtent, leftExtent), k);
    }

    static void Bar(ScrollBar bar, PxRect? place, int max, int page, int value)
    {
        if (place is not { } r) { bar.Visible = false; return; }
        bar.Bounds = new Rectangle(r.X, r.Y, r.W, r.H);
        bar.Minimum = 0;
        bar.LargeChange = Math.Max(1, page);
        bar.SmallChange = Math.Max(16, page / 20);
        bar.Maximum = max + bar.LargeChange - 1;
        bar.Value = Math.Clamp(value, 0, max);
        bar.Visible = true;
        bar.BringToFront();
    }

    /// <summary>Lowest bottom edge of every control on the form, including hidden ones (Generate, Email and Email Apptrain start hidden)
    /// and children inside panels, in the form's own pixels (already scaled).</summary>
    internal static int ContentBottom(Control parent)
    {
        var bottom = 0;
        foreach (Control c in parent.Controls)
        {
            var b = c.Controls.Count > 0 ? c.Top + ContentBottom(c) : c.Bottom;
            if (c.Bottom > b) b = c.Bottom;
            if (b > bottom) bottom = b;
        }
        return bottom;
    }

    void HookWheel(Control c)
    {
        c.MouseWheel += OnWheel;
        c.Enter += (_, _) => ScrollIntoView(c);
        c.ControlAdded += (_, e) => { if (e.Control is { } x) HookWheel(x); };
        foreach (Control x in c.Controls) HookWheel(x);
    }

    protected override void OnMouseWheel(MouseEventArgs e) { OnWheel(this, e); }

    /// <summary>Tabbing to a control below or right of the visible part scrolls it into view (the old AutoScroll did this).</summary>
    void ScrollIntoView(Control c)
    {
        if (Plan is not { } p || ReferenceEquals(c, _form) || c.IsDisposed || !_form.Contains(c)) return;
        var r = _form.RectangleToClient(c.Parent!.RectangleToScreen(c.Bounds));
        var sy = _sy; var sx = _sx;
        if (r.Bottom - sy > p.View.H) sy = r.Bottom - p.View.H + 8;
        if (r.Top - sy < 0) sy = Math.Max(0, r.Top - 8);
        if (p.MaxScrollX > 0) { if (r.Right - sx > p.View.W) sx = r.Right - p.View.W + 8; if (r.Left - sx < 0) sx = Math.Max(0, r.Left - 8); }
        if (sy != _sy || sx != _sx) { _sy = sy; _sx = sx; Refit(); }
    }

    void OnWheel(object? sender, MouseEventArgs e)
    {
        if (Plan is not { MaxScrollY: > 0 }) return;
        _sy = Math.Clamp(_sy - e.Delta, 0, Plan.MaxScrollY);
        Refit();
        if (e is HandledMouseEventArgs h) h.Handled = true;
    }

    const uint GA_PARENT = 1;
    [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)] struct RECT { public int Left, Top, Right, Bottom; }
    [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)] struct POINT { public int X, Y; }
    [System.Runtime.InteropServices.DllImport("user32.dll")] static extern IntPtr GetAncestor(IntPtr hwnd, uint flags);
    [System.Runtime.InteropServices.DllImport("user32.dll")] static extern IntPtr GetDesktopWindow();
    [System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool GetClientRect(IntPtr hwnd, out RECT rect);
    [System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool ClientToScreen(IntPtr hwnd, ref POINT p);
}

internal static class StudentUnitsInline
{
    /// <summary>The visible page the inline view fills: the scrolling Student Reporting page around Teacher Home. Teacher Home itself is a fixed
    /// size panel (scaled by Windows with the DPI) that can be taller or shorter than what is on screen, so it is not used.</summary>
    internal static Control Viewport(Control page) => page.Parent is ScrollableControl { AutoScroll: true } scrolling ? scrolling : page;

    /// <summary>Shows the form inside the visible page in place of the page's content, and waits until Close. Teacher Home is only hidden,
    /// so the search box, the student list and the selected student are kept.</summary>
    public static async Task ShowAsync(Control page, StudentUnitsForm form)
    {
        var done = new TaskCompletionSource();
        var viewport = Viewport(page);
        var ownViewport = !ReferenceEquals(viewport, page);
        var hidden = ownViewport ? new List<Control>() : page.Controls.Cast<Control>().Where(c => c.Visible).ToList();
        var scrolled = viewport is ScrollableControl sc ? sc.AutoScrollPosition : Point.Empty;
        var host = new StudentUnitsInlineHost(form);
        form.StartPosition = FormStartPosition.Manual;
        form.FormClosed += (_, _) => done.TrySetResult();
        viewport.SuspendLayout();
        if (ownViewport) { page.Visible = false; if (viewport is ScrollableControl s0) s0.AutoScrollPosition = Point.Empty; }
        foreach (var c in hidden) c.Visible = false;
        if (viewport is ScrollableControl pageScroll) host.AttachTo(pageScroll);
        viewport.Controls.Add(host);
        host.BringToFront();
        viewport.ResumeLayout(true);
        try
        {
            host.Start();
            await done.Task;
        }
        finally
        {
            // Always put the home page back, including when Start throws, so the panel cannot stay blank.
            viewport.SuspendLayout();
            host.Detach();
            viewport.Controls.Remove(host);
            foreach (var c in hidden) c.Visible = true;
            if (ownViewport) page.Visible = true;
            viewport.ResumeLayout(true);
            if (ownViewport && viewport is ScrollableControl s1) s1.AutoScrollPosition = new Point(-scrolled.X, -scrolled.Y);
            host.Dispose();
            // 19 Dec 2026: back on Teacher Home, the page's own single scroll bar and scroll area come back.
            if (viewport is StudentReportingHost.StudentReportingPage homePage && !homePage.IsDisposed) homePage.EnsureScrollExtent();
        }
    }
}
