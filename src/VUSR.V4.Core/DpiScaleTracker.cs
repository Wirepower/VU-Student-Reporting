namespace VUSR.SharePoint.Core;

/// <summary>
/// 4.0.0 (Frank, 6 Dec 2026 9:19am and 9:21am): Student Reporting did not grow with Windows scaling inside the Hub, and changing the scaling
/// while the Hub was open scrambled the Student Unit Report. Windows Forms' own scaling cannot be relied on there: the screens are hosted
/// inside the WPF window, Windows Forms scales once from the scaling Windows had at sign-in (not the screen's), and on a live change it scales
/// fonts it already scaled and leaves the boxes. So Student Reporting scales itself, from one record per control in 100% (96 DPI) design
/// units: every box, gap and font is the design value times the screen scale. A live change applies the record again at the new scale,
/// so 100 to 125 to 150 to 200 and back to 100 gives exactly the layout a fresh start at that scaling gives.
/// When the screen's own code moves or resizes a control (a row shown, a button hidden), the record follows it. While Windows is in the
/// middle of a scaling change, moves and font changes made by Windows Forms itself are ignored.
/// Pure (no Windows Forms types), so the tests check the rules directly.
/// </summary>
#if SRDPI_INTERNAL
internal
#else
public
#endif
sealed class DpiScaleTracker<T> where T : class
{
    public readonly record struct Box(int X, int Y, int W, int H)
    {
        public int Right => X + W;
        public int Bottom => Y + H;
    }

    public readonly record struct Edges(int Left, int Top, int Right, int Bottom);

    /// <summary>What to set on one control at a scale.</summary>
    public readonly record struct Placed(T Control, Box Bounds, bool SetSize, float? FontPixels, Edges Margin, Edges Padding, (int W, int H) MinSize, (int W, int H) MaxSize);

    sealed class Rec
    {
        public double X, Y, W, H;
        public double? FontPt;
        public bool AutoSize;
        public (double L, double T, double R, double B) Margin, Padding;
        public (double W, double H) Min, Max;
        public int Order;
    }

    readonly Dictionary<T, Rec> _recs = new(ReferenceEqualityComparer.Instance);
    int _order;

    /// <summary>The scale the controls are at now (1 = 100%).</summary>
    public double K { get; private set; } = 1;
    public bool Applying { get; private set; }
    public bool InTransition { get; private set; }
    public int Count => _recs.Count;
    public bool Has(T c) => _recs.ContainsKey(c);
    public IReadOnlyList<T> Members() => _recs.Keys.ToList();

    /// <summary>The 100% box of a recorded control (for anchored children: the distance to the parent's right and bottom edges).</summary>
    public (double X, double Y, double W, double H)? DesignBox(T c) => _recs.TryGetValue(c, out var r) ? (r.X, r.Y, r.W, r.H) : null;

    /// <summary>Records a control again from its current pixels at the current scale (after its parent took a size from outside, such as the Hub
    /// page, the controls anchored to the parent's right or bottom edge are recorded where they now are).</summary>
    public void Rerecord(T c, Box now)
    {
        if (!_recs.TryGetValue(c, out var r)) return;
        var k = K;
        r.X = now.X / k; r.Y = now.Y / k;
        if (!r.AutoSize) { r.W = now.W / k; r.H = now.H / k; }
    }

    /// <summary>A box anchored to its parent's far edge: <paramref name="farGap"/> is its 100% distance to that edge. With both edges anchored it
    /// stretches, with only the far edge it keeps its size. <paramref name="parentNow"/> is the parent's inside size in pixels now.</summary>
    public static (int Start, int Length) Anchored(double start, double length, double farGap, bool near, bool far, int parentNow, double k)
    {
        var (a, len) = Span(start, length, k);
        if (!far) return (a, len);
        var gap = (int)Math.Round(farGap * k, MidpointRounding.AwayFromZero);
        if (near) return (a, Math.Max(0, parentNow - gap - a));
        return (parentNow - gap - len, len);
    }

    /// <summary>Records a control as it is now. Its current pixels are at the current scale <see cref="K"/>. A font in points is a 100% design size.</summary>
    public void Register(T c, Box now, double? fontPt, bool autoSize, Edges margin, Edges padding, (int W, int H) min, (int W, int H) max)
    {
        var k = K;
        _recs[c] = new Rec
        {
            X = now.X / k, Y = now.Y / k, W = now.W / k, H = now.H / k, FontPt = fontPt, AutoSize = autoSize,
            Margin = (margin.Left / k, margin.Top / k, margin.Right / k, margin.Bottom / k),
            Padding = (padding.Left / k, padding.Top / k, padding.Right / k, padding.Bottom / k),
            Min = (min.W / k, min.H / k), Max = (max.W / k, max.H / k), Order = _order++,
        };
    }

    public void Forget(T c) => _recs.Remove(c);

    /// <summary>The screen's own code moved or resized the control: the record follows (ignored while applying or during a Windows scaling change).</summary>
    public void Moved(T c, Box now)
    {
        if (Applying || InTransition || !_recs.TryGetValue(c, out var r)) return;
        var k = K;
        r.X = now.X / k; r.Y = now.Y / k;
        if (!r.AutoSize) { r.W = now.W / k; r.H = now.H / k; }
    }

    /// <summary>The screen's own code set a font in points (a 100% design size).</summary>
    public void FontSet(T c, double pt)
    {
        if (Applying || InTransition || !_recs.TryGetValue(c, out var r)) return;
        r.FontPt = pt;
    }

    /// <summary>Margins, padding and minimum and maximum sizes have no change event. Before scaling, any that the screen's code changed since
    /// the last scaling (they differ from what was set) are recorded again from their current pixels at the current scale.</summary>
    public void Sync(T c, Edges margin, Edges padding, (int W, int H) min, (int W, int H) max)
    {
        if (!_recs.TryGetValue(c, out var r)) return;
        var k = K;
        if (margin != new Edges(R(r.Margin.L, k), R(r.Margin.T, k), R(r.Margin.R, k), R(r.Margin.B, k)))
            r.Margin = (margin.Left / k, margin.Top / k, margin.Right / k, margin.Bottom / k);
        if (padding != new Edges(R(r.Padding.L, k), R(r.Padding.T, k), R(r.Padding.R, k), R(r.Padding.B, k)))
            r.Padding = (padding.Left / k, padding.Top / k, padding.Right / k, padding.Bottom / k);
        if (min != (R(r.Min.W, k), R(r.Min.H, k))) r.Min = (min.W / k, min.H / k);
        if (max != (R(r.Max.W, k), R(r.Max.H, k))) r.Max = (max.W / k, max.H / k);
    }

    public void AutoSizeChanged(T c, bool autoSize) { if (_recs.TryGetValue(c, out var r)) r.AutoSize = autoSize; }

    /// <summary>Windows has started a scaling change: changes from now until <see cref="Plan"/> are Windows Forms' own and are ignored.</summary>
    public void BeginTransition() => InTransition = true;

    /// <summary>Edge rounding: a box from x to x + w lands on round(x k) to round((x + w) k), so neighbours that touch at 100% still touch.</summary>
    public static (int Start, int Length) Span(double start, double length, double k)
    {
        var a = (int)Math.Round(start * k, MidpointRounding.AwayFromZero);
        var b = (int)Math.Round((start + length) * k, MidpointRounding.AwayFromZero);
        return (a, Math.Max(0, b - a));
    }

    /// <summary>A 100% font size in points as pixels at a scale (9 pt is 12 px at 100%, 15 px at 125%).</summary>
    public static float FontPixels(double pt, double k) => (float)(pt * 96.0 / 72.0 * k);

    static int R(double v, double k) => (int)Math.Round(v * k, MidpointRounding.AwayFromZero);

    /// <summary>Everything to set at scale <paramref name="k"/>, in the order the controls were recorded (parents before children).
    /// Call <see cref="EndApply"/> after setting them.</summary>
    public IReadOnlyList<Placed> Plan(double k)
    {
        if (k <= 0 || double.IsNaN(k)) k = 1;
        Applying = true;
        K = k;
        var list = new List<Placed>(_recs.Count);
        foreach (var (c, r) in _recs.OrderBy(p => p.Value.Order))
        {
            var (x, w) = Span(r.X, r.W, k); var (y, h) = Span(r.Y, r.H, k);
            list.Add(new Placed(c, new Box(x, y, w, h), !r.AutoSize, r.FontPt is { } pt ? FontPixels(pt, k) : null,
                new Edges(R(r.Margin.L, k), R(r.Margin.T, k), R(r.Margin.R, k), R(r.Margin.B, k)),
                new Edges(R(r.Padding.L, k), R(r.Padding.T, k), R(r.Padding.R, k), R(r.Padding.B, k)),
                (R(r.Min.W, k), R(r.Min.H, k)), (R(r.Max.W, k), R(r.Max.H, k))));
        }
        return list;
    }

    public void EndApply() { Applying = false; InTransition = false; }
}
