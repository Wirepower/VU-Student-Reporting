using System.Globalization;

namespace VUSR.SharePoint.Core;

/// <summary>14 Dec 2026 (Frank, Mockup A approved "Build Mockup A"): the full-width Student Reporting page's right column. Read only, worked out
/// from data the page already holds: the student's qualification units, the unit ticks the EXEMPLAR PROFILING ALERT! uses, the Exemplar unit
/// percentages, the Units requiring improvement (ProfilingCorrespondence.ListedUnits, the same list as Email Profiling Correspondence), the
/// card counts and the notice and register counts. Ticks are only changed in Check Students Units.</summary>
public static class StudentReportingSummary
{
    public const string UnitsTitle = "Student units and profiling";
    public const string UnitsSubtitle = "Same data as Check Students Units · read only";
    public const string UnitsFooter = "Highlighted in red: units requiring improvement. Ticks are changed only in Check Students Units.";
    public const string WhyTitle = "Why the profiling alert shows";
    public const string AttendanceTitle = "Attendance and cards";
    public const string AlertName = "EXEMPLAR PROFILING ALERT!";
    /// <summary>At most this many ticked units are named in the Why box; the rest are counted.</summary>
    public const int MaxReasonUnits = 5;

    /// <summary>One row of the read-only units list.</summary>
    public sealed record UnitRow(string Code, string Title, bool Ticked, string Experience, string Demonstration, bool Improvement);

    /// <summary>The Why the profiling alert shows box: a bold headline and the reason lines.</summary>
    public sealed record AlertReason(bool Showing, string Headline, IReadOnlyList<string> Lines);

    /// <summary>The qualification's units in Student Units order with the tick, the shown Experience and Demonstration figures (N/A when
    /// Exemplar has no figure or was not read) and whether the unit is on the Units requiring improvement list.</summary>
    public static IReadOnlyList<UnitRow> Units(QualificationDefinition? qualification, IReadOnlyDictionary<string, bool>? flags,
        ProfilingSnapshot? profiling, IEnumerable<string>? improvementCodes)
    {
        var q = qualification ?? Qualifications.Uee30820;
        var ticks = Ticks(flags);
        var improve = new HashSet<string>(improvementCodes ?? Array.Empty<string>(), StringComparer.OrdinalIgnoreCase);
        var list = new List<UnitRow>(q.Units.Count);
        foreach (var u in q.Units)
        {
            UnitProfilingScores? s = null;
            if (profiling is { Loaded: true }) profiling.Units.TryGetValue(u.Code, out s);
            list.Add(new UnitRow(u.Code, u.Title, ticks.TryGetValue(u.Code, out var t) && t,
                ExemplarUnitProgressParser.FormatPercent(s?.Experience), ExemplarUnitProgressParser.FormatPercent(s?.Demonstration), improve.Contains(u.Code)));
        }
        return list;
    }

    static Dictionary<string, bool> Ticks(IReadOnlyDictionary<string, bool>? flags)
    {
        var d = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        if (flags is null) return d;
        foreach (var (k, v) in flags) d[k.Trim()] = v || (d.TryGetValue(k.Trim(), out var o) && o);
        return d;
    }

    public static string TickedText(IReadOnlyList<UnitRow> rows) => $"{rows.Count(r => r.Ticked)} of {rows.Count} units ticked";

    /// <summary>0 to 1: the ticked share of the units (the progress bar).</summary>
    public static double TickedFraction(IReadOnlyList<UnitRow> rows) => rows.Count == 0 ? 0 : rows.Count(r => r.Ticked) / (double)rows.Count;

    public static string ImprovementText(int n) => n switch
    {
        0 => "No units requiring improvement",
        1 => "1 unit requiring improvement",
        _ => n.ToString(CultureInfo.InvariantCulture) + " units requiring improvement"
    };

    /// <summary>Why the EXEMPLAR PROFILING ALERT! shows (or not), from the same inputs and rule as ExemplarProfilingAlert.ShouldShow:
    /// 8 or more weeks of outstanding cards, or a ticked unit below 100% Experience or Demonstration (N/A does not count).</summary>
    public static AlertReason Reason(bool lookupSuccessful, int? missingWeeks, ProfilingSnapshot? profiling, IReadOnlyDictionary<string, bool>? flags,
        QualificationDefinition? qualification, bool profilingException)
    {
        if (profilingException)
            return new(false, AlertName + " is not showing.", ["This student has a profiling exception in force until its review date."]);
        if (!lookupSuccessful)
            return new(false, AlertName + " is not showing.", ["Exemplar profiling has not been read for this student (Profiling API not connected, still checking, or the student was not found)."]);
        var q = qualification ?? Qualifications.Uee30820;
        var below = BelowFull(profiling, flags, q);
        var cardsDue = missingWeeks >= ExemplarProfilingAlert.MissingWeeksThreshold;
        var cardsLine = "Outstanding profiling cards: " + (missingWeeks is null ? "none outstanding (—)" : missingWeeks == 0 ? "none outstanding (0)"
            : $"{missingWeeks} week{(missingWeeks == 1 ? "" : "s")}" + (cardsDue ? " (8 or more)" : " (under 8)"));
        if (!ExemplarProfilingAlert.ShouldShow(lookupSuccessful, missingWeeks, profiling, flags))
        {
            var why = profiling is { Loaded: true }
                ? "No ticked unit is below 100% Experience or Demonstration, and fewer than 8 weeks of profiling cards are outstanding."
                : "Fewer than 8 weeks of profiling cards are outstanding. The unit percentages have not loaded (or could not be read).";
            return new(false, AlertName + " is not showing.", [why, cardsLine]);
        }
        var lines = new List<string>();
        string headline;
        if (below.Count > 0)
        {
            headline = AlertName + (below.Count == 1 ? " shows because a ticked unit is below 100%:" : " shows because ticked units are below 100%:");
            foreach (var b in below.Take(MaxReasonUnits)) lines.Add(b);
            if (below.Count > MaxReasonUnits) lines.Add($"and {below.Count - MaxReasonUnits} more ticked unit{(below.Count - MaxReasonUnits == 1 ? "" : "s")} below 100% (see the units list)");
            lines.Add(cardsLine);
        }
        else
        {
            headline = AlertName + " shows because 8 or more weeks of profiling cards are outstanding:";
            lines.Add(cardsLine);
        }
        return new(true, headline, lines);
    }

    /// <summary>"CODE Title: Experience 62%, Demonstration 48%" for each ticked unit below 100%, in Student Units order.</summary>
    public static IReadOnlyList<string> BelowFull(ProfilingSnapshot? profiling, IReadOnlyDictionary<string, bool>? flags, QualificationDefinition? qualification)
    {
        if (profiling is not { Loaded: true } || flags is null) return Array.Empty<string>();
        var q = qualification ?? Qualifications.Uee30820;
        var ticks = Ticks(flags);
        var order = q.Units.Select(u => u.Code).Concat(ticks.Keys).Distinct(StringComparer.OrdinalIgnoreCase);
        var list = new List<string>();
        foreach (var code in order)
        {
            if (!ticks.TryGetValue(code, out var t) || !t) continue;
            if (!profiling.Units.TryGetValue(code, out var s) || s is null) continue;
            if (!ExemplarProfilingAlert.IsBelowFull(s.Experience) && !ExemplarProfilingAlert.IsBelowFull(s.Demonstration)) continue;
            var title = q.TitleFor(code);
            list.Add($"{code}{(title.Length > 0 ? " " + title : "")}: Experience {ExemplarUnitProgressParser.FormatPercent(s.Experience)}, Demonstration {ExemplarUnitProgressParser.FormatPercent(s.Demonstration)}");
        }
        return list;
    }

    /// <summary>The Attendance and cards box: card figures, the notice counts since the last Student Progress Report, this year's register
    /// counts (EHA-125) and the last card submission.</summary>
    public static IReadOnlyList<(string Key, string Value)> Attendance(bool cardsRead, int? outstanding, int? notVerified, int? verified, string? lastCard,
        int late, int early, int absent, bool registersShown, int registerLate, int registerAbsent)
    {
        static string N(int? v) => v?.ToString(CultureInfo.InvariantCulture) ?? "—";
        return
        [
            ("Profiling cards", cardsRead ? $"Outstanding {N(outstanding)} · Not verified {N(notVerified)} · Verified {N(verified)}" : "Not read (Exemplar not connected)"),
            ("Since then (notices)", $"Late {late} · Early {early} · Absent {absent}"),
            ("Registers this year", registersShown ? $"Late {registerLate} · Absent {registerAbsent}" : "No linked register"),
            ("Last card submission", cardsRead ? (string.IsNullOrWhiteSpace(lastCard) ? "—" : lastCard!) : "—"),
        ];
    }
}

/// <summary>14 Dec 2026: where the right column's three boxes go, in device pixels at scale k, inside a column of width x height. Used by the
/// page and by the DPI checks. 14 Dec 2026 (Frank approved fit-right): the Why and Attendance boxes always sit one above the other, UNDER the
/// units list, at the column's width. The units box takes the rest of the height and its list scrolls.</summary>
public static class StudentSummaryLayout
{
    public const int Gap = 10, UnitsMinHeight = 200;
    public readonly record struct Rect(int X, int Y, int W, int H)
    {
        public int Right => X + W;
        public int Bottom => Y + H;
    }
    public readonly record struct Plan(Rect Units, Rect Why, Rect Attendance);

    static int S(double v, double k) => (int)Math.Round(v * k, MidpointRounding.AwayFromZero);

    /// <summary><paramref name="whyHeight"/> and <paramref name="attendanceHeight"/> are the boxes' needed heights at the column's width.</summary>
    public static Plan Arrange(int width, int height, double k, int whyHeight, int attendanceHeight)
    {
        var gap = S(Gap, k);
        var unitsH = Math.Max(S(UnitsMinHeight, k), height - gap - whyHeight - gap - attendanceHeight);
        var top = unitsH + gap;
        return new(new Rect(0, 0, width, unitsH), new Rect(0, top, width, whyHeight), new Rect(0, top + whyHeight + gap, width, attendanceHeight));
    }
}

/// <summary>14 Dec 2026 (Frank approved the fit-right layout). How the Student Reporting page uses the window width. Widths are 100% design
/// pixels (compare a window width divided by the scale).</summary>
public enum StudentReportingFitMode
{
    /// <summary>The page is wide enough for both columns: the right column (units list, then Why and Attendance under it) has the fixed width its
    /// longest unit needs, at the right; the left side stretches to fill the rest of the width.</summary>
    Wide,
    /// <summary>Too narrow for both columns side by side (but the left column fits): the units box, Why and Attendance sit below the left side's
    /// Submit section, each the full page width. The left side fills the page width.</summary>
    Below,
    /// <summary>Even the left column alone is wider than the window: the page keeps its design width and scrolls sideways, as before.</summary>
    Sideways,
}

public static class StudentReportingFit
{
    public const int FormWidth = 1409, LeftColumnLeft = 8, LeftColumnWidth = 880, ColumnGap = 12, PageMargin = 8;
    public const int SummaryLeft = LeftColumnLeft + LeftColumnWidth + ColumnGap;
    /// <summary>The narrowest the right column is ever made (100%). The real width is worked out when the page is laid out, from the longest unit
    /// code and name in the loaded units (<see cref="FitWidth"/>), this only guards against an empty or very short list.</summary>
    public const int MinRightColumn = 560;
    /// <summary>The left column with its margins: below this the left column itself does not fit.</summary>
    public const int LeftFitsWidth = LeftColumnLeft + LeftColumnWidth + PageMargin;

    static int S(double v, double k) => (int)Math.Round(v * k, MidpointRounding.AwayFromZero);

    /// <summary>The right column width in device pixels: the units box's padding either side, then the Done column, the Unit column wide enough
    /// for the longest code and name (<paramref name="unitCell"/>), the Experience and Demonstration columns and the list's scroll bar. Never
    /// narrower than <see cref="MinRightColumn"/> at the scale.</summary>
    public static int FitWidth(int pad, int done, int unitCell, int experience, int demonstration, int scrollBar, double k)
        => Math.Max(S(MinRightColumn, k), 2 * pad + done + unitCell + experience + demonstration + scrollBar);

    /// <summary>The page width in device pixels at which both columns fit side by side, for a right column of <paramref name="rightColumn"/> pixels.</summary>
    public static int WideThreshold(int rightColumn, double k) => S(SummaryLeft, k) + rightColumn + S(PageMargin, k);

    /// <summary>The same threshold in 100% design pixels.</summary>
    public static double WideThresholdDesign(int rightColumn, double k) => WideThreshold(rightColumn, k) / k;

    public readonly record struct Columns(StudentReportingFitMode Mode, int LeftWidth, int SummaryLeft, int SummaryWidth);

    /// <summary>Where the columns go for a page <paramref name="pageWidth"/> pixels wide (device pixels at scale k) and a right column of
    /// <paramref name="rightColumn"/> pixels. The left side's width is the page width less its margins (and the right column and the gap when
    /// beside it), never narrower than its design width. Below, the summary starts at the left margin and takes the full page width.</summary>
    public static Columns Plan(int pageWidth, double k, int rightColumn)
    {
        var margin = S(PageMargin, k); var left = S(LeftColumnLeft, k); var design = S(LeftColumnWidth, k);
        if (pageWidth < S(LeftFitsWidth, k)) return new(StudentReportingFitMode.Sideways, design, left, design);
        if (pageWidth >= WideThreshold(rightColumn, k))
        {
            var summaryLeft = pageWidth - margin - rightColumn;
            return new(StudentReportingFitMode.Wide, Math.Max(design, summaryLeft - S(ColumnGap, k) - left), summaryLeft, rightColumn);
        }
        var w = Math.Max(design, pageWidth - left - margin);
        return new(StudentReportingFitMode.Below, w, left, w);
    }

    public static StudentReportingFitMode Mode(double pageWidthDesign, int rightColumnDesign)
    {
        if (pageWidthDesign >= SummaryLeft + rightColumnDesign + PageMargin) return StudentReportingFitMode.Wide;
        if (pageWidthDesign >= LeftFitsWidth) return StudentReportingFitMode.Below;
        return StudentReportingFitMode.Sideways;
    }
}
