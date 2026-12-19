namespace VUSR.SharePoint.Core;

/// <summary>A rectangle in device pixels (kept free of System.Drawing so the rules are testable anywhere).</summary>
public readonly record struct PxRect(int X, int Y, int W, int H)
{
    public int Right => X + W;
    public int Bottom => Y + H;
    public bool IsEmpty => W <= 0 || H <= 0;
    public PxRect Intersect(PxRect o)
    {
        var x = Math.Max(X, o.X); var y = Math.Max(Y, o.Y);
        var r = Math.Min(Right, o.Right); var b = Math.Min(Bottom, o.Bottom);
        return r <= x || b <= y ? new PxRect(x, y, 0, 0) : new PxRect(x, y, r - x, b - y);
    }
    public bool Contains(PxRect o) => o.X >= X && o.Y >= Y && o.Right <= Right && o.Bottom <= Bottom;
}

/// <summary>Where the inline Student Unit Report goes and which scroll bars it needs.</summary>
/// <param name="View">The area the report is drawn in (host pixels), inside the part of the host that is really on screen, less the bars.</param>
/// <param name="VBar">The vertical bar's place, or null when the report fits the height.</param>
/// <param name="HBar">The horizontal bar's place, or null when the report fits the width.</param>
/// <param name="Form">The report's place inside <see cref="View"/> at the given scroll (never above the top or left of the view at scroll 0).</param>
public sealed record StudentUnitsViewportPlan(PxRect View, PxRect? VBar, PxRect? HBar, PxRect Form, int MaxScrollX, int MaxScrollY, int ScrollX, int ScrollY);

/// <summary>
/// 4.0.0 (Frank, 6 Dec 2026 1:18pm, top and bottom of the Student Unit Report cut off with no scroll bar at 1024 x 603). The report used a
/// Windows Forms AutoScroll panel docked to fill the Student Reporting page. Its scroll bars sit on the panel's own edges and it scrolls only
/// as far as the panel is tall. When the panel is bigger than what is actually on screen (the hosted Student Reporting window is sized from the
/// WPF area, and the hosting chain can leave it taller and wider than the visible part), the bars and the rows past the visible part are off
/// screen and the panel believes the report already fits, so nothing scrolls. Now the host works out the part of itself that is really
/// visible (inside every parent window, the Hub window included), draws the report and its own scroll bars inside that part only, keeps the
/// report's top at the top of that part (never centred upwards), centres it across only when it fits the width, and scrolls exactly as far as
/// the report is taller or wider than that part.
/// </summary>
public static class StudentUnitsViewport
{
    public static StudentUnitsViewportPlan Plan(PxRect client, PxRect visible, int contentW, int contentH, int scrollX, int scrollY, int barW, int barH)
    {
        var area = client.Intersect(visible);
        if (area.IsEmpty) area = client;   // not on screen yet: lay out in the whole client area
        contentW = Math.Max(1, contentW); contentH = Math.Max(1, contentH);
        var needV = contentH > area.H;
        var needH = contentW > area.W - (needV ? barW : 0);
        if (needH && !needV) needV = contentH > area.H - barH;
        var viewW = Math.Max(1, area.W - (needV ? barW : 0));
        var viewH = Math.Max(1, area.H - (needH ? barH : 0));
        var view = new PxRect(area.X, area.Y, viewW, viewH);
        var maxX = Math.Max(0, contentW - viewW);
        var maxY = Math.Max(0, contentH - viewH);
        var sx = Math.Clamp(scrollX, 0, maxX);
        var sy = Math.Clamp(scrollY, 0, maxY);
        var left = contentW <= viewW ? (viewW - contentW) / 2 : -sx;
        var top = -sy;
        PxRect? vbar = needV ? new PxRect(area.X + viewW, area.Y, barW, viewH) : null;
        PxRect? hbar = needH ? new PxRect(area.X, area.Y + viewH, viewW, barH) : null;
        return new StudentUnitsViewportPlan(view, vbar, hbar, new PxRect(left, top, contentW, contentH), maxX, maxY, sx, sy);
    }

    /// <summary>A control (report pixels) can be brought fully into view by some scroll position (or is already in view).</summary>
    public static bool Reachable(StudentUnitsViewportPlan p, PxRect control)
    {
        bool Axis(int a0, int a1, int view, int max, bool scrolls, int offsetAtZero)
        {
            // on-screen position = offsetAtZero + a - s, s in [0, max]
            var lo = Math.Max(0, offsetAtZero + a1 - view);
            var hi = Math.Min(scrolls ? max : 0, offsetAtZero + a0);
            return a1 - a0 <= view ? lo <= hi : offsetAtZero + a0 - (scrolls ? max : 0) <= 0;
        }
        var fitsW = p.MaxScrollX == 0;
        var offX = fitsW ? p.Form.X : 0;
        return Axis(control.X, control.Right, p.View.W, p.MaxScrollX, !fitsW, offX) && Axis(control.Y, control.Bottom, p.View.H, p.MaxScrollY, p.MaxScrollY > 0, 0);
    }
}

/// <summary>4.0.0 (Frank, 6 Dec 2026 3:05pm): the width of the open "Select a student from list" drop-down. It was only as wide as the closed combo, so the
/// red (requires profiling attention) tag was cut off. The width is the widest row (check box, text, scroll bar, border), never narrower than
/// the combo, never wider than the screen's working area. When a row is still too long at that cap, its red tag is drawn smaller.</summary>
public static class StudentDropWidth
{
    public const int TextLeft = 22, TextRight = 2, Border = 4, MinWidth = 120;
    public const double SmallMarkerScale = 0.85;

    public static int Needed(int widestTextPx, bool scrollBar, int scrollBarPx) => TextLeft + Math.Max(0, widestTextPx) + TextRight + (scrollBar ? scrollBarPx : 0) + Border;

    /// <summary>The drop-down width: the needed width, at least the combo's, at most the cap (the working area width less a small margin).</summary>
    public static int Width(int needed, int comboWidth, int cap)
    {
        var w = Math.Max(Math.Max(needed, comboWidth), MinWidth);
        return cap > 0 ? Math.Min(w, Math.Max(cap, Math.Min(comboWidth, cap))) : w;
    }

    /// <summary>Left offset from the combo so the list stays on the screen: 0 when it fits to the right, otherwise moved left.</summary>
    public static int Left(int comboScreenLeft, int width, int workLeft, int workRight)
    {
        var x = 0;
        if (comboScreenLeft + width > workRight) x = workRight - width - comboScreenLeft;
        if (comboScreenLeft + x < workLeft) x = workLeft - comboScreenLeft;
        return x;
    }

    /// <summary>14 Dec 2026 (fixes): the closed list's width for its longest text: the 3D border (2 each side), the text inset (2) and the gap
    /// before the arrow (2), the arrow, and the padding TextRenderer.DrawText adds each side (a sixth of the font height, rounded up), plus 2 to spare.</summary>
    public static int ClosedWidth(int widestTextPx, int arrowPx, int fontHeightPx) =>
        2 + 2 + Math.Max(0, widestTextPx) + 2 * (int)Math.Ceiling(Math.Max(0, fontHeightPx) / 6.0) + 2 + arrowPx + 2 + 2;

    /// <summary>True when the red tag must be drawn smaller: the student's text and the tag do not fit in the room for the row.</summary>
    public static bool NeedsSmallMarker(int headPx, int markerPx, int roomPx) => headPx + markerPx > roomPx;
}
