namespace VUSR.SharePoint.Core;

/// <summary>3.0.0 AQ and 4.0.0 (6 Dec 2026): which earlier-letter buttons show on Student units.
/// Open existing letter only shows when there is a letter to open. Browse to existing letter stays available
/// so a letter with a different name can still be picked by hand.</summary>
public static class AtsLetterButtons
{
    public static bool ShowOpen(bool letterTools, int letterCount) => letterTools && letterCount > 0;
    public static bool ShowBrowse(bool letterTools) => letterTools;
}

/// <summary>4.0.0 (Frank, 6 Dec 2026 1:25am): the two bottom rows of Student units, centred on the form (96 DPI design pixels) with only the
/// controls that show. Row 1 is Letter, the letter list, Open existing letter and Browse to existing letter. Row 2 is Generate, Email Profiling
/// Correspondence and Email Authority to Sit. With Open hidden, Browse moves to the centre.</summary>
public static class BottomRowLayout
{
    public const double CentreX = StudentUnitsInlineFit.DesignWidth / 2.0;
    public const int LabelWidth = 70, ListWidth = 470, OpenWidth = 170, BrowseWidth = 190, LabelGap = 5, Gap = 10, ButtonGap = 16;

    /// <summary>Left edges for items of these widths, each with its own gap before it (the first gap is ignored), centred on <see cref="CentreX"/>.</summary>
    public static int[] Centre(IReadOnlyList<int> widths, IReadOnlyList<int> gapsBefore)
    {
        var total = 0;
        for (var i = 0; i < widths.Count; i++) total += widths[i] + (i > 0 ? gapsBefore[i] : 0);
        var x = (int)Math.Round(CentreX - total / 2.0);
        var lefts = new int[widths.Count];
        for (var i = 0; i < widths.Count; i++) { if (i > 0) x += gapsBefore[i]; lefts[i] = x; x += widths[i]; }
        return lefts;
    }

    /// <summary>Row 1: (X, Width) for the shown controls, keyed "label", "list", "open", "browse".</summary>
    public static IReadOnlyDictionary<string, (int X, int Width)> LetterTools(bool letters, bool open, bool browse)
    {
        var items = new List<(string Key, int W, int Gap)>();
        if (letters) { items.Add(("label", LabelWidth, 0)); items.Add(("list", ListWidth, LabelGap)); }
        if (open) items.Add(("open", OpenWidth, Gap));
        if (browse) items.Add(("browse", BrowseWidth, Gap));
        var lefts = Centre(items.Select(i => i.W).ToList(), items.Select(i => i.Gap).ToList());
        return items.Select((it, i) => (it.Key, (lefts[i], it.W))).ToDictionary(p => p.Key, p => p.Item2);
    }

    /// <summary>Row 2: (X, Width) for the shown buttons, keyed "generate", "profiling", "lea". 283 wide, or 250 when all three show.</summary>
    public static IReadOnlyDictionary<string, (int X, int Width)> Actions(bool generate, bool profiling, bool lea)
    {
        var keys = new List<string>();
        if (generate) keys.Add("generate");
        if (profiling) keys.Add("profiling");
        if (lea) keys.Add("lea");
        var w = keys.Count == 3 ? LetterButtonLayout.CompactWidth : LetterButtonLayout.Width;
        var lefts = Centre(keys.Select(_ => w).ToList(), keys.Select(_ => ButtonGap).ToList());
        return keys.Select((k, i) => (k, (lefts[i], w))).ToDictionary(p => p.k, p => p.Item2);
    }
}
