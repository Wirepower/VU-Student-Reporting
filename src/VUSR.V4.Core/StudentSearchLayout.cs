namespace VUSR.SharePoint.Core;

/// <summary>14 Dec 2026 (Mockup A): the size of the Search student pick list, in device pixels at scale k. Every size is its 100% design value times k
/// (text is never shrunk). The column widths grow to the widest text in the list (so nothing is cut) up to the room the screen gives; only then do
/// names and emails end with an ellipsis. Used by the pick list and by the DPI checks.</summary>
public static class StudentSearchLayout
{
    /// <summary>100% design values: padding each side, header row, list row, vertical room round the footer text, and the narrowest columns
    /// (Student ID, Name, Email, Block group).</summary>
    public const int Pad = 10, HeaderH = 26, RowH = 26, FooterPad = 6, Border = 1;
    public static readonly int[] MinCols = [84, 150, 210, 124];

    /// <summary>VisibleRows is how many rows show at once (all of them unless the screen has no room, then the list scrolls).</summary>
    public readonly record struct Plan(int Width, int Height, int HeaderH, int RowH, int FooterH, int Pad, int[] Cols, bool Trimmed, int VisibleRows);

    static int S(double v, double k) => (int)Math.Round(v * k, MidpointRounding.AwayFromZero);

    /// <param name="colNeeds">the widest text in each column, in pixels (header included), without padding</param>
    /// <param name="maxWidth">the most the popup may take (the screen's working area minus a margin)</param>
    /// <param name="footerHeight">the footer text's height in pixels when it wraps to the popup's inner width, from <see cref="FooterWidth"/></param>
    /// <param name="maxHeight">the most the popup may take (the room under or over the search box); the list scrolls when 20 rows do not fit</param>
    public static Plan Arrange(double k, int rows, int[] colNeeds, int maxWidth, Func<int, int> footerHeight, int maxHeight = int.MaxValue)
    {
        var pad = S(Pad, k);
        var cell = S(8, k);   // text indent inside a column
        var cols = new int[MinCols.Length];
        for (var i = 0; i < cols.Length; i++) cols[i] = Math.Max(S(MinCols[i], k), (i < colNeeds.Length ? colNeeds[i] : 0) + 2 * cell);
        var width = cols.Sum() + 2 * pad + 2 * S(Border, k);
        var trimmed = false;
        if (width > maxWidth)
        {   // take the excess from the widest columns first, never below the 100% minimums x k
            trimmed = true;
            var over = width - maxWidth;
            while (over > 0)
            {
                var j = Enumerable.Range(0, cols.Length).OrderByDescending(i => cols[i] - S(MinCols[i], k)).First();
                var room = cols[j] - S(MinCols[j], k);
                if (room <= 0) break;
                var cut = Math.Min(room, over);
                cols[j] -= cut; over -= cut;
            }
            if (over > 0)
            {   // a screen narrower than the minimums (a very small window at a high scale): squeeze every column alike, text ends with an ellipsis
                var avail = Math.Max(cols.Length * S(24, k), maxWidth - 2 * pad - 2 * S(Border, k));
                var sum = cols.Sum();
                for (var i = 0; i < cols.Length; i++) cols[i] = Math.Max(S(24, k), (int)Math.Floor(cols[i] * (double)avail / sum));
            }
            width = cols.Sum() + 2 * pad + 2 * S(Border, k);
        }
        var inner = width - 2 * pad - 2 * S(Border, k);
        var footerH = footerHeight(Math.Max(1, inner)) + 2 * S(FooterPad, k);
        var chrome = S(Border, k) * 2 + S(HeaderH, k) + footerH;
        var visible = rows;
        if (chrome + rows * S(RowH, k) > maxHeight) visible = Math.Min(rows, Math.Max(Math.Min(3, rows), (maxHeight - chrome) / Math.Max(1, S(RowH, k))));
        var height = chrome + visible * S(RowH, k);
        return new Plan(width, height, S(HeaderH, k), S(RowH, k), footerH, pad, cols, trimmed, visible);
    }

    /// <summary>The width the footer text may use inside a popup of this width.</summary>
    public static int FooterWidth(int popupWidth, double k) => Math.Max(1, popupWidth - 2 * S(Pad, k) - 2 * S(Border, k));
}
