using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>A control that does its own scaling (the inline Student Unit Report). <see cref="SrDpi"/> leaves it and everything inside it alone
/// and tells it the scale.</summary>
internal interface ISelfScaling
{
    void ScaleChanged(double k);
}

/// <summary>
/// 4.0.0 (Frank, 6 Dec 2026 9:19am, 9:21am): Student Reporting grows with Windows scaling like the rest of the Hub. Each screen (the
/// Student Reporting page, every dialog, the embedded settings) is built at 100% and handed to <see cref="Manage"/>. When its window exists
/// and whenever the scaling changes, every box, gap and font is set from its 100% record times the screen's scale (<see cref="DpiScaleTracker{T}"/>).
/// Windows Forms' own scaling is switched off inside these screens (AutoScaleMode None), so nothing is scaled twice. Fonts are set in
/// pixels, so they are the same size whatever scaling Windows had when the person signed in.
/// </summary>
internal static class SrDpi
{
    sealed class Root
    {
        public readonly Control Control;
        public readonly DpiScaleTracker<Control> Tracker = new();
        public bool Pending, Released;
        public int Silent;   // 6.0.0 full width: > 0 while a host moves controls itself (the move is not a new 100% place)
        public Root(Control c) => Control = c;
        public IReadOnlyList<Control> Members() => Tracker.Members();
    }

    static readonly System.Runtime.CompilerServices.ConditionalWeakTable<Control, Root> Roots = new();
    static readonly System.Runtime.CompilerServices.ConditionalWeakTable<Control, Root> Owner = new();

    /// <summary>The scale a managed screen is at now (1 at 100%). A control not yet in a managed screen is still at its 100% size, so 1.</summary>
    public static double ScaleOf(Control c)
    {
        if (Owner.TryGetValue(c, out var o)) return o.Tracker.K;
        for (var p = c; p is not null; p = p.Parent)
            if (Roots.TryGetValue(p, out var r) || Owner.TryGetValue(p, out r)) return r.Tracker.K;
        return 1.0;
    }

    /// <summary>6.0.0 full width: the 100% box of a control in a managed screen, or null.</summary>
    public static (double X, double Y, double W, double H)? DesignBoxOf(Control c) => Owner.TryGetValue(c, out var o) ? o.Tracker.DesignBox(c) : null;

    /// <summary>6.0.0 full width: runs <paramref name="move"/> without the moves it makes being recorded as new 100% places (the inline Student Unit Report spreads its controls across a wide page this way).</summary>
    public static void Silently(Control screen, Action move)
    {
        if (!Owner.TryGetValue(screen, out var o) && !Roots.TryGetValue(screen, out o)) { move(); return; }
        o.Silent++;
        try { move(); } finally { o.Silent--; }
    }

    /// <summary>Takes over the scaling of a screen built at 100%. Safe to call more than once.</summary>
    public static void Manage(Control root)
    {
        if (Roots.TryGetValue(root, out _)) return;
        var r = new Root(root);
        Roots.Add(root, r);
        if (root is ContainerControl cc) cc.AutoScaleMode = AutoScaleMode.None;
        Register(r, root);
        root.HandleCreated += (_, _) => ApplyNow(r);
        root.DpiChangedBeforeParent += (_, _) => r.Tracker.BeginTransition();
        root.DpiChangedAfterParent += (_, _) => { r.Tracker.BeginTransition(); ApplySoon(r); };
        if (root is Form f)
        {
            f.Shown += (_, _) => KeepOnScreen(f);
            f.DpiChanged += (_, e) =>
            {
                if (r.Released) return;
                // Moved to a screen with another scaling: place it where Windows suggests and lay it out again from the 100% record.
                r.Tracker.BeginTransition();
                e.Cancel = true;
                f.Location = e.SuggestedRectangle.Location;
                ApplySoon(r);
            };
        }
        if (root.IsHandleCreated) ApplyNow(r);
    }

    /// <summary>After scaling, a dialog that is now bigger than its screen's working area is made to fit (it scrolls) and kept on the screen.</summary>
    static void KeepOnScreen(Form form)
    {
        if (!form.TopLevel || form.WindowState != FormWindowState.Normal) return;
        var wa = Screen.FromControl(form).WorkingArea;
        if (form.MinimumSize.Width > wa.Width || form.MinimumSize.Height > wa.Height)
            form.MinimumSize = new Size(Math.Min(form.MinimumSize.Width, wa.Width), Math.Min(form.MinimumSize.Height, wa.Height));
        if (form.Width > wa.Width || form.Height > wa.Height)
        {
            form.AutoScroll = true;
            form.Size = new Size(Math.Min(form.Width, wa.Width), Math.Min(form.Height, wa.Height));
        }
        if (form.Right > wa.Right) form.Left = Math.Max(wa.Left, wa.Right - form.Width);
        if (form.Bottom > wa.Bottom) form.Top = Math.Max(wa.Top, wa.Bottom - form.Height);
        if (form.Left < wa.Left) form.Left = wa.Left;
        if (form.Top < wa.Top) form.Top = wa.Top;
    }

    static double ScaleFor(Control c) => c.IsHandleCreated ? Math.Max(0.5, c.DeviceDpi / 96.0) : 1.0;

    static void ApplySoon(Root r)
    {
        if (r.Pending) return;
        r.Pending = true;
        void Run() { r.Pending = false; ApplyNow(r); }
        if (r.Control.IsHandleCreated) r.Control.BeginInvoke(Run); else Run();
    }

    static void ApplyNow(Root r)
    {
        var root = r.Control;
        if (root.IsDisposed || r.Released) return;
        var k = ScaleFor(root);
        var old = r.Tracker.K;
        foreach (var c in r.Members())
            if (!c.IsDisposed)
                r.Tracker.Sync(c, new(c.Margin.Left, c.Margin.Top, c.Margin.Right, c.Margin.Bottom), new(c.Padding.Left, c.Padding.Top, c.Padding.Right, c.Padding.Bottom),
                    (c.MinimumSize.Width, c.MinimumSize.Height), (c.MaximumSize.Width, c.MaximumSize.Height));
        var plan = r.Tracker.Plan(k);
        try
        {
            root.SuspendLayout();
            foreach (var p in plan)
            {
                var c = p.Control;
                if (c.IsDisposed) continue;
                if (c is ContainerControl cc && cc.AutoScaleMode != AutoScaleMode.None) cc.AutoScaleMode = AutoScaleMode.None;
                // an owner-drawn list may set its row height from its font: scale the height it had before the font changes
                var itemHeight = c is ListBox { DrawMode: not DrawMode.Normal } lb0 ? lb0.ItemHeight : 0;
                if (p.FontPixels is { } px && (c.Font.Unit != GraphicsUnit.Pixel || Math.Abs(c.Font.Size - px) > 0.01f))
                    c.Font = new Font(c.Font.FontFamily, px, c.Font.Style, GraphicsUnit.Pixel);
                c.Margin = new Padding(p.Margin.Left, p.Margin.Top, p.Margin.Right, p.Margin.Bottom);
                c.Padding = new Padding(p.Padding.Left, p.Padding.Top, p.Padding.Right, p.Padding.Bottom);
                c.MinimumSize = new Size(p.MinSize.W, p.MinSize.H);
                c.MaximumSize = new Size(p.MaxSize.W, p.MaxSize.H);
                if (ReferenceEquals(c, root))
                {
                    // The screen itself: a dialog takes its scaled client size, a hosted page keeps the size its host gives it.
                    if (c is Form { TopLevel: true } form && p.SetSize) form.ClientSize = new Size(p.Bounds.W, p.Bounds.H);
                }
                else if (c.Dock == DockStyle.Fill) { }
                else
                {
                    var b = Placement(r, c, p, k);
                    if (p.SetSize) c.Bounds = b; else c.Location = b.Location;
                }
                if (Math.Abs(old - k) > 0.0001) ScaleExtras(c, k / old, itemHeight);
                if (c is ISelfScaling s) s.ScaleChanged(k);
            }
        }
        finally
        {
            r.Tracker.EndApply();
            root.ResumeLayout(true);
        }
        // A page sized by the Hub, and controls anchored to a right or bottom edge, are recorded where they now are, so their distance to the
        // edge stays right at the next change.
        foreach (var c in r.Members())
            if (!c.IsDisposed && (ReferenceEquals(c, root) ? root is not Form { TopLevel: true } : c.Dock == DockStyle.None && (c.Anchor & (AnchorStyles.Right | AnchorStyles.Bottom)) != 0))
                r.Tracker.Rerecord(c, BoxOf(c, r));
    }

    /// <summary>Where a control goes at scale <paramref name="k"/>: its 100% box times the scale, measured from the parent's left and top, or
    /// from its right and bottom when it is anchored there (its parent may have been given a size by the Hub). Inside a scrolled panel the
    /// scroll position is added back.</summary>
    static Rectangle Placement(Root r, Control c, DpiScaleTracker<Control>.Placed p, double k)
    {
        var box = new Rectangle(p.Bounds.X, p.Bounds.Y, p.Bounds.W, p.Bounds.H);
        var parent = c.Parent;
        if (parent != null && c.Dock == DockStyle.None && (c.Anchor & (AnchorStyles.Right | AnchorStyles.Bottom)) != 0
            && r.Tracker.DesignBox(c) is { } d && r.Tracker.DesignBox(parent) is { } pd)
        {
            // the parent's inside size at 100%: its recorded size less its border (and less nothing for the screen itself, recorded inside)
            var borderW = ReferenceEquals(parent, r.Control) && parent is Form { TopLevel: true } ? 0 : parent.Width - parent.ClientSize.Width;
            var borderH = ReferenceEquals(parent, r.Control) && parent is Form { TopLevel: true } ? 0 : parent.Height - parent.ClientSize.Height;
            var innerW = pd.W - borderW / r.Tracker.K; var innerH = pd.H - borderH / r.Tracker.K;
            var a = c.Anchor;
            var (x, w) = DpiScaleTracker<Control>.Anchored(d.X, d.W, innerW - d.X - d.W, (a & AnchorStyles.Left) != 0, (a & AnchorStyles.Right) != 0, parent.ClientSize.Width, k);
            var (y, h) = DpiScaleTracker<Control>.Anchored(d.Y, d.H, innerH - d.Y - d.H, (a & AnchorStyles.Top) != 0, (a & AnchorStyles.Bottom) != 0, parent.ClientSize.Height, k);
            box = new Rectangle(x, y, p.SetSize ? w : box.Width, p.SetSize ? h : box.Height);
        }
        if (parent is ScrollableControl { AutoScroll: true } sc) box.Offset(sc.AutoScrollPosition);
        return box;
    }

    /// <summary>Sizes that are not boxes: fixed table rows and columns, splitter places, list and grid columns and rows. They are in the
    /// pixels of the scale the screen is at (its code sets them at that scale), so they take the change of scale.</summary>
    static void ScaleExtras(Control c, double f, int itemHeight = 0)
    {
        static int S(int v, double f) => (int)Math.Round(v * f, MidpointRounding.AwayFromZero);
        switch (c)
        {
            case TableLayoutPanel t:
                foreach (ColumnStyle cs in t.ColumnStyles) if (cs.SizeType == SizeType.Absolute) cs.Width = (float)(cs.Width * f);
                foreach (RowStyle rs in t.RowStyles) if (rs.SizeType == SizeType.Absolute) rs.Height = (float)(rs.Height * f);
                break;
            case SplitContainer sp:
                try
                {
                    sp.Panel1MinSize = S(sp.Panel1MinSize, f); sp.Panel2MinSize = S(sp.Panel2MinSize, f);
                    sp.SplitterDistance = S(sp.SplitterDistance, f);
                }
                catch (Exception e) when (e is ArgumentException or InvalidOperationException) { }
                break;
            case ListView lv:
                foreach (ColumnHeader h in lv.Columns) if (h.Width > 0) h.Width = S(h.Width, f);
                break;
            case DataGridView g:
                g.RowTemplate.Height = S(g.RowTemplate.Height, f);
                // Row fonts set by code (bold group headings) follow the grid's scaled font.
                for (var i = 0; i < g.Rows.Count; i++)
                {
                    var rf = g.Rows[i].HasDefaultCellStyle ? g.Rows[i].DefaultCellStyle.Font : null;
                    if (rf != null) g.Rows[i].DefaultCellStyle.Font = new Font(g.Font, rf.Style);
                }
                if (g.AutoSizeRowsMode == DataGridViewAutoSizeRowsMode.None)
                    for (var i = 0; i < g.Rows.Count; i++) { try { g.Rows[i].Height = Math.Max(4, S(g.Rows[i].Height, f)); } catch (InvalidOperationException) { /* a row added or removed while scaling: that row keeps its height (shared with the Tracker, which has no Hub log) */ } }
                if (g.ColumnHeadersHeightSizeMode != DataGridViewColumnHeadersHeightSizeMode.AutoSize) g.ColumnHeadersHeight = Math.Max(4, S(g.ColumnHeadersHeight, f));
                g.RowHeadersWidth = Math.Max(4, S(g.RowHeadersWidth, f));
                foreach (DataGridViewColumn col in g.Columns)
                    if (col.AutoSizeMode != DataGridViewAutoSizeColumnMode.Fill && col.InheritedAutoSizeMode != DataGridViewAutoSizeColumnMode.Fill) col.Width = Math.Max(4, S(col.Width, f));
                break;
            case ListBox lb when lb.DrawMode != DrawMode.Normal:
                lb.ItemHeight = Math.Max(1, Math.Min(255, S(itemHeight > 0 ? itemHeight : lb.ItemHeight, f)));
                break;
        }
    }

    static DpiScaleTracker<Control>.Box BoxOf(Control c, Root r)
    {
        if (ReferenceEquals(c, r.Control) && c is Form { TopLevel: true } f) return new(0, 0, f.ClientSize.Width, f.ClientSize.Height);
        // inside a scrolled panel the place is recorded as if it were not scrolled
        var off = !ReferenceEquals(c, r.Control) && c.Parent is ScrollableControl { AutoScroll: true } sc ? sc.AutoScrollPosition : Point.Empty;
        return new(c.Left - off.X, c.Top - off.Y, c.Width, c.Height);
    }

    static void Register(Root r, Control c)
    {
        if (r.Tracker.Has(c)) return;
        // A font in pixels was set by this class (a control moved between screens): turn it back into its 100% points.
        double pt = c.Font.Unit == GraphicsUnit.Pixel ? c.Font.Size * 72.0 / 96.0 / r.Tracker.K : c.Font.SizeInPoints;
        r.Tracker.Register(c, BoxOf(c, r), pt, c.AutoSize && c is not Form,
            new(c.Margin.Left, c.Margin.Top, c.Margin.Right, c.Margin.Bottom), new(c.Padding.Left, c.Padding.Top, c.Padding.Right, c.Padding.Bottom),
            (c.MinimumSize.Width, c.MinimumSize.Height), (c.MaximumSize.Width, c.MaximumSize.Height));
        Owner.AddOrUpdate(c, r);
        if (c is ContainerControl cc && !ReferenceEquals(c, r.Control)) cc.AutoScaleMode = AutoScaleMode.None;
        c.LocationChanged += OnMoved;
        c.SizeChanged += OnMoved;
        c.FontChanged += OnFont;
        c.AutoSizeChanged += OnAutoSize;
        c.Disposed += OnDisposed;
        c.DpiChangedBeforeParent += OnBefore;
        if (c is ISelfScaling) return;   // it scales its own content
        c.ControlAdded += OnAdded;
        c.ControlRemoved += OnRemoved;
        foreach (Control child in c.Controls) Register(r, child);
    }

    static void Forget(Root r, Control c)
    {
        if (!r.Tracker.Has(c)) return;
        r.Tracker.Forget(c);
        Owner.Remove(c);
        c.LocationChanged -= OnMoved; c.SizeChanged -= OnMoved; c.FontChanged -= OnFont; c.AutoSizeChanged -= OnAutoSize; c.Disposed -= OnDisposed;
        c.ControlAdded -= OnAdded; c.ControlRemoved -= OnRemoved; c.DpiChangedBeforeParent -= OnBefore;
        foreach (Control child in c.Controls) Forget(r, child);
    }

    static void OnBefore(object? s, EventArgs e)
    {
        if (s is Control c && Owner.TryGetValue(c, out var r)) r.Tracker.BeginTransition();
    }

    static void OnMoved(object? s, EventArgs e)
    {
        if (s is Control c && Owner.TryGetValue(c, out var r) && r.Silent == 0) r.Tracker.Moved(c, BoxOf(c, r));
    }

    static void OnFont(object? s, EventArgs e)
    {
        if (s is not Control c || !Owner.TryGetValue(c, out var r) || r.Tracker.Applying || r.Tracker.InTransition) return;
        // The screen's code set a font in points (100% design size): record it and show it at the current scale.
        if (c.Font.Unit == GraphicsUnit.Pixel) return;
        r.Tracker.FontSet(c, c.Font.SizeInPoints);
        var k = r.Tracker.K;
        if (Math.Abs(k - 1) > 0.001 || c.Font.Unit != GraphicsUnit.Pixel)
        {
            var px = DpiScaleTracker<Control>.FontPixels(c.Font.SizeInPoints, k);
            c.Font = new Font(c.Font.FontFamily, px, c.Font.Style, GraphicsUnit.Pixel);
        }
    }

    static void OnAutoSize(object? s, EventArgs e)
    {
        if (s is Control c && Owner.TryGetValue(c, out var r)) r.Tracker.AutoSizeChanged(c, c.AutoSize);
    }

    static void OnDisposed(object? s, EventArgs e)
    {
        if (s is Control c && Owner.TryGetValue(c, out var r)) Forget(r, c);
    }

    static void OnAdded(object? s, ControlEventArgs e)
    {
        if (s is not Control parent || e.Control is not { } c || !Owner.TryGetValue(parent, out var r)) return;
        // A control the screen adds later (a resit row, a list of chips) is placed by its code at the current scale.
        var k = r.Tracker.K;
        var wasNew = !r.Tracker.Has(c);
        Register(r, c);
        if (wasNew) ScaleNewFonts(r, c, k);
    }

    /// <summary>Fonts of a newly added control are 100% sizes in points: show them at the current scale (its boxes were placed by code at this scale).</summary>
    static void ScaleNewFonts(Root r, Control c, double k)
    {
        if (c is ISelfScaling) return;
        var f = c.Font;
        if (f.Unit != GraphicsUnit.Pixel)
        {
            var px = DpiScaleTracker<Control>.FontPixels(f.SizeInPoints, k);
            c.Font = new Font(f.FontFamily, px, f.Style, GraphicsUnit.Pixel);
        }
        foreach (Control child in c.Controls) ScaleNewFonts(r, child, k);
    }

    static void OnRemoved(object? s, ControlEventArgs e)
    {
        if (s is Control parent && e.Control is { } c && Owner.TryGetValue(parent, out var r)) Forget(r, c);
    }
}
