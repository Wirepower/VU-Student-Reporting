namespace VUSR.SharePoint.Core;

/// <summary>3.0.0 rebuild item 2 (Frank, 22 Nov 2026): Student Units shows inside the Student Reporting page instead of a pop-up.
/// 4.0.0 (Frank, 6 Dec 2026 9:19am): the original 1415 wide layout is shown at its normal size times the Windows scaling and the page scrolls
/// when it is bigger. It is never zoomed down to fit (the old zoom-to-fit and compact layout made the text smaller as the scaling rose and
/// overlapped rows). The numbers here are in 96 DPI design pixels. Choose, ZoomFor and CompactTops remain for the layout checks only.</summary>
public static class StudentUnitsInlineFit
{
    public const int DesignWidth = 1415;
    public const double OriginalMinZoom = 0.75;
    /// <summary>The largest gap kept between rows in the compact layout.</summary>
    public const int CompactGap = 6;
    /// <summary>The logo height in the compact layout (the original is 160).</summary>
    public const int CompactLogoHeight = 64;

    public sealed record Fit(bool Original, double Zoom, int DesignHeight);

    /// <summary>The zoom that fits a design size into the available device pixels at a DPI scale (1.0, 1.25, 1.5). Never above 1 x DPI-free zoom of 1.5.</summary>
    public static double ZoomFor(int availableW, int availableH, double dpiScale, int designW, int designH)
    {
        if (dpiScale <= 0 || double.IsNaN(dpiScale)) dpiScale = 1;
        if (availableW <= 0 || availableH <= 0 || designW <= 0 || designH <= 0) return OriginalMinZoom;
        return Math.Min(1.5, Math.Min(availableW / (designW * dpiScale), availableH / (designH * dpiScale)));
    }

    /// <summary>Original layout when its zoom is 75% or more, otherwise the compact layout at its own zoom.</summary>
    public static Fit Choose(int availableW, int availableH, double dpiScale, int originalHeight, int compactHeight)
    {
        var z = ZoomFor(availableW, availableH, dpiScale, DesignWidth, originalHeight);
        return z >= OriginalMinZoom ? new(true, z, originalHeight) : new(false, ZoomFor(availableW, availableH, dpiScale, DesignWidth, compactHeight), compactHeight);
    }

    /// <summary>4.0.0 (6 Dec 2026): where the form goes in the visible page (device pixels). The form is never cut to the page: when it is
    /// still larger <c>Scroll</c> is true and the host scrolls.</summary>
    public sealed record Placement(Fit Fit, double Px, (int X, int Y, int W, int H) Form, bool Scroll);

    /// <summary>4.0.0 (Frank, 6 Dec 2026 9:19am): the report is shown at its normal size times the Windows scaling, never zoomed down to fit
    /// (text got smaller as the scaling rose). The original layout is always used. It is centred across the page when there is room and
    /// starts at the top. When it is wider or taller than the page, the page scrolls.</summary>
    public static Placement PlaceForm(int viewW, int viewH, double dpiScale, int originalHeight, int compactHeight)
    {
        _ = compactHeight;
        if (dpiScale <= 0 || double.IsNaN(dpiScale)) dpiScale = 1;
        var px = dpiScale;
        var w = (int)Math.Round(DesignWidth * px, MidpointRounding.AwayFromZero); var h = (int)Math.Round(originalHeight * px, MidpointRounding.AwayFromZero);
        var left = Math.Max(0, (viewW - w) / 2);
        return new(new Fit(true, 1.0, originalHeight), px, (left, 0, w, h), w > viewW || h > viewH);
    }

    /// <summary>A control's place inside the form (device pixels) from its 96 DPI design place, with edge rounding so controls that touch
    /// at 100% still touch and never overlap. In the compact layout a top-level control uses its compact top, and the logo its compact height.</summary>
    public static (int X, int Y, int W, int H) PlaceControl((int X, int Y, int W, int H) design, int? compactTop, double px, bool compactLogo = false)
    {
        var (x, y, w, h) = design;
        if (compactTop is { } ct) y = ct;
        if (compactLogo && h > 0) { w = (int)Math.Round(w * CompactLogoHeight / (double)h); h = CompactLogoHeight; }
        var (sx, sw) = DpiScaleTracker<object>.Span(x, w, px); var (sy, sh) = DpiScaleTracker<object>.Span(y, h, px);
        return (sx, sy, Math.Max(1, sw), Math.Max(1, sh));
    }

    /// <summary>Compact rows: each control keeps its order and left-right place. Vertical gaps wider than <see cref="CompactGap"/> between
    /// occupied bands are closed up to it. Controls that overlap a band move with it. Returns the new tops and the new design height.</summary>
    public static (IReadOnlyList<int> Tops, int Height) CompactTops(IReadOnlyList<(int Top, int Height)> items, int bottomPadding = 8)
    {
        if (items.Count == 0) return ([], 0);
        // Occupied bands from the union of the controls' vertical extents.
        var bands = new List<(int A, int B)>();
        foreach (var (t, h) in items.OrderBy(x => x.Top))
        {
            var b = t + Math.Max(0, h);
            if (bands.Count > 0 && t <= bands[^1].B) bands[^1] = (bands[^1].A, Math.Max(bands[^1].B, b));
            else bands.Add((t, b));
        }
        var shift = new int[bands.Count];
        var removed = Math.Max(0, bands[0].A - CompactGap);
        shift[0] = removed;
        for (var i = 1; i < bands.Count; i++)
        {
            var gap = bands[i].A - bands[i - 1].B;
            if (gap > CompactGap) removed += gap - CompactGap;
            shift[i] = removed;
        }
        int BandOf(int top) { for (var i = bands.Count - 1; i >= 0; i--) if (top >= bands[i].A) return i; return 0; }
        var tops = items.Select(x => x.Top - shift[BandOf(x.Top)]).ToList();
        return (tops, bands[^1].B - shift[^1] + bottomPadding);
    }
}
