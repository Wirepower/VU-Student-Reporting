namespace VUSR.SharePoint.Core;

/// <summary>4.0.0 review 6 Dec 2026 (DPI): sizes for Student Reporting rows built after the page was scaled by Windows (125%, 150%, 175%).
/// The page's applied scale is read from its width against its 100% width, so the same code is right at every scaling and after a
/// move to a monitor with other scaling. At 100% every value is the 100% value.</summary>
public static class SrDpiLayout
{
    /// <summary>The applied scale from a control's current width and its 100% width (1 when unknown).</summary>
    public static double DesignScale(int currentWidth, int designWidth) => designWidth <= 0 || currentWidth <= 0 ? 1.0 : currentWidth / (double)designWidth;

    /// <summary>A 100% pixel value at an applied scale.</summary>
    public static int Scaled(int designPx, double scale) => (int)Math.Round(designPx * scale);

    /// <summary>Resit reminder banner: one row per reminder, at most <paramref name="maxRows"/> rows, then it scrolls.</summary>
    public const int ResitRowHeight = 24, ResitMaxRows = 3, ResitWidth = 568, ResitBaseHeight = 20, ClearWidth = 60, ClearGap = 6;

    public readonly record struct ResitRows(int RowHeight, int RowWidth, int LabelWidth, int ClearLeft, int ClearTop, int ClearWidth, int ClearHeight, int BannerHeight, int Extra);

    /// <summary>The row, label, Clear button and banner sizes for <paramref name="items"/> reminders at scale <paramref name="k"/>.</summary>
    public static ResitRows Resit(int items, bool withClear, int scrollBarWidth, double k)
    {
        var rowH = Scaled(ResitRowHeight, k);
        var rowW = Scaled(ResitWidth, k) - (items > ResitMaxRows ? scrollBarWidth + 2 : 0);
        var clearW = Scaled(ClearWidth, k);
        var clearLeft = rowW - Scaled(ClearWidth + 2, k);
        var labelW = rowW - (withClear ? Scaled(ClearWidth + ClearGap, k) : 0);
        var banner = items <= 0 ? 0 : Scaled(Math.Min(items, ResitMaxRows) * ResitRowHeight, k);
        var extra = Math.Max(0, banner - Scaled(ResitBaseHeight, k));
        return new(rowH, rowW, labelW, clearLeft, Scaled(1, k), clearW, rowH - Scaled(2, k), banner, extra);
    }

    /// <summary>The student list width: its 100% width, less the Add to completion list... button and its gap (176) when that button shows.</summary>
    public static int StudentsListWidth(int fullWidth, bool completionButtonShown, double scale) => Scaled(fullWidth - (completionButtonShown ? 176 : 0), scale);

    /// <summary>14 Dec 2026 (Mockup A): the Students by employer and Add to completion list... button widths (100%) and the gap before each.</summary>
    public const int EmployerButtonWidth = 150, CompletionButtonWidth = 170, RowGap = 6;

    public readonly record struct StudentsRowPlan(int ListWidth, int EmployerLeft, int CompletionLeft);

    /// <summary>14 Dec 2026 (fixes): how much wider the student list gets: enough to show its longest text (<paramref name="needed"/>), never
    /// more than the row's spare room to the page's right margin, never narrower than it is.</summary>
    public static int StudentListGrowth(int listWidth, int needed, int room) => Math.Max(0, Math.Min(needed - listWidth, room));

    /// <summary>14 Dec 2026 (fixes): where an Exemplar card value starts: its own place, or just after its caption when the caption reaches past it.</summary>
    public static int ValueLeft(int captionLeft, int captionWidth, int valueLeft) => Math.Max(valueLeft, captionLeft + captionWidth);

    /// <summary>14 Dec 2026 (Mockup A): the student row in 100% units. The list starts at <paramref name="listLeft"/> and is <paramref name="fullWidth"/>
    /// wide when neither button shows; each button that shows takes its width and gap from the list. Order: list, Students by employer, Add to completion list...</summary>
    public static StudentsRowPlan StudentsRow(int listLeft, int fullWidth, bool employerShown, bool completionShown)
    {
        var list = fullWidth - (employerShown ? EmployerButtonWidth + RowGap : 0) - (completionShown ? CompletionButtonWidth + RowGap : 0);
        var x = listLeft + list + RowGap;
        var employer = x;
        if (employerShown) x += EmployerButtonWidth + RowGap;
        return new(list, employer, x);
    }
}
