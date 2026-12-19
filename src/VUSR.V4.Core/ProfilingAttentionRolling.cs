using System.Globalization;

namespace VUSR.SharePoint.Core;

/// <summary>What one rolling scan run will check: the slice (due students, oldest first) plus the on-list students due a recheck.</summary>
public sealed record RollingScanPlan(IReadOnlyList<string> Ids, int Slice, int NeverOrFailed, int Rechecks, int CycleDays, int Active);

/// <summary>
/// 4.0.0 rolling scan (Frank, 6 Dec 2026 1:25pm): instead of one long scan of every active student, each weekday the first Hub of the Owner,
/// a Manager or an Admin with the page that opens on or after that day checks a slice in the background (one scan at a time across PCs, the
/// existing lock). The cycle stays Weekly, Fortnightly (default) or Monthly and sets how often every active student is checked: within 5, 10 or
/// a calendar month of weekdays. Each student's due day is their last successful check (the saved result's CheckedUtc) plus one cycle of
/// weekdays. The slice is the smallest even daily number that still checks everyone by their due day, so a missed day is caught up at the next
/// open and the cycle corrects itself. Students never checked, or not checked last time, go first, then the oldest checks. Students on the list
/// (red or amber) are also rechecked once their last check is more than half a cycle old, so they drop off sooner after catching up.
/// Working days are Monday to Friday.
/// </summary>
public static class RollingScan
{
    static readonly CultureInfo Au = CultureInfo.GetCultureInfo("en-AU");

    public static bool IsWeekday(DateOnly d) => d.DayOfWeek is not (DayOfWeek.Saturday or DayOfWeek.Sunday);

    /// <summary>Weekdays in the calendar month of <paramref name="d"/> (20 to 23).</summary>
    public static int WeekdaysInMonth(DateOnly d)
    {
        var n = 0;
        for (var x = new DateOnly(d.Year, d.Month, 1); x.Month == d.Month; x = x.AddDays(1)) if (IsWeekday(x)) n++;
        return n;
    }

    /// <summary>Weekdays in one cycle: Weekly 5, Fortnightly 10, Monthly the weekdays of the current calendar month (about 21).</summary>
    public static int CycleDays(AutoScanFrequency f, DateOnly today) => f switch
    {
        AutoScanFrequency.Weekly => 5, AutoScanFrequency.Monthly => WeekdaysInMonth(today), _ => 10,
    };

    /// <summary>Half a cycle: an on-list student is rechecked once their last check is more than this many weekdays old (3, 5 or 10).</summary>
    public static int RecheckDays(AutoScanFrequency f) => f switch
    {
        AutoScanFrequency.Weekly => 3, AutoScanFrequency.Monthly => 10, _ => 5,
    };

    /// <summary>Weekdays after <paramref name="from"/> up to and including <paramref name="to"/> (0 when to is not after from).</summary>
    public static int WorkingDaysBetween(DateOnly from, DateOnly to)
    {
        if (to <= from) return 0;
        var n = 0;
        for (var d = from.AddDays(1); d <= to; d = d.AddDays(1)) if (IsWeekday(d)) n++;
        return n;
    }

    /// <summary>The day <paramref name="n"/> weekdays after <paramref name="d"/>.</summary>
    public static DateOnly AddWorkingDays(DateOnly d, int n)
    {
        while (n > 0) { d = d.AddDays(1); if (IsWeekday(d)) n--; }
        return d;
    }

    public static DateOnly NextWeekday(DateOnly d) { do d = d.AddDays(1); while (!IsWeekday(d)); return d; }

    /// <summary>The day of the last automatic run that finished (a rolling run or an earlier full auto scan). Manual scans don't count.</summary>
    public static DateOnly? LastRunDay(IEnumerable<AttentionScanHistory> history, Func<DateTimeOffset, DateOnly>? toLocal = null)
    {
        toLocal ??= Local;
        return history.Where(h => h.Automatic && !h.Cancelled && !h.FailedOnly).Select(h => (DateTimeOffset?)h.FinishedUtc).Max() is { } f ? toLocal(f) : null;
    }

    public static AttentionScanHistory? LastRun(IEnumerable<AttentionScanHistory> history) =>
        history.Where(h => h.Automatic && !h.Cancelled && !h.FailedOnly).OrderByDescending(h => h.FinishedUtc).FirstOrDefault();

    public static DateOnly Local(DateTimeOffset utc) => DateOnly.FromDateTime(utc.ToLocalTime().DateTime);

    /// <summary>Runs once a weekday: on a weekday not yet run today, or at a weekend open when a weekday since the last run was missed.</summary>
    public static bool IsDue(AutoScanSettings s, DateOnly? lastRun, DateOnly today)
    {
        if (!s.On) return false;
        if (lastRun is not DateOnly last) return true;
        if (last >= today) return false;
        return IsWeekday(today) || WorkingDaysBetween(last, today) > 0;
    }

    /// <summary>Today when due, otherwise the next weekday.</summary>
    public static DateOnly NextRun(AutoScanSettings s, DateOnly? lastRun, DateOnly today) => IsDue(s, lastRun, today) ? today : NextWeekday(today);

    /// <summary>About how many students a run checks once the cycle has settled: the active students spread over the cycle's weekdays.</summary>
    public static int DailyEstimate(int active, AutoScanFrequency f, DateOnly today) => active <= 0 ? 0 : (int)Math.Ceiling(active / (double)CycleDays(f, today));

    /// <summary>The students one run checks. <paramref name="saved"/> are the saved results (any format saved since 4.0.0; CheckedUtc is the
    /// last check). Only a successful check (Checked) counts as checked.</summary>
    public static RollingScanPlan Choose(IEnumerable<string> activeIds, IReadOnlyDictionary<string, AttentionResult> saved, AutoScanFrequency f, DateOnly today,
        Func<DateTimeOffset, DateOnly>? toLocal = null)
    {
        toLocal ??= Local;
        var n = CycleDays(f, today);
        var rows = new List<(string Id, DateOnly? Last, DateTimeOffset At, int Day)>();
        foreach (var raw in activeIds.Select(StudentId.Normalize).Where(i => i.Length > 0).Distinct(StringComparer.Ordinal))
        {
            saved.TryGetValue(raw, out var r);
            DateOnly? last = r is { Checked: true } && r.CheckedUtc != default ? toLocal(r.CheckedUtc) : null;
            int day;   // 1 = must be checked today
            if (last is not DateOnly l) day = 1;
            else
            {
                var due = AddWorkingDays(l, n);
                day = due <= today ? 1 : Math.Min(n, 1 + WorkingDaysBetween(today, due));
            }
            rows.Add((raw, last, last is null ? DateTimeOffset.MinValue : r!.CheckedUtc, day));
        }
        // Never checked or failed last time first, then the oldest successful check.
        var ordered = rows.OrderBy(x => x.Last is null ? 0 : 1).ThenBy(x => x.At).ThenBy(x => x.Id, StringComparer.Ordinal).ToList();
        // The smallest even daily number that checks everyone by their due day.
        var slice = 0;
        for (var k = 1; k <= n; k++)
        {
            var need = rows.Count(x => x.Day <= k);
            slice = Math.Max(slice, (int)Math.Ceiling(need / (double)k));
        }
        var ids = ordered.Take(slice).Select(x => x.Id).ToList();
        var chosen = ids.ToHashSet(StringComparer.Ordinal);
        var rechecks = 0;
        var half = RecheckDays(f);
        foreach (var x in ordered)
        {
            if (chosen.Contains(x.Id) || x.Last is not DateOnly l || !saved.TryGetValue(x.Id, out var r)) continue;
            if (r.OnList && !r.Removed && WorkingDaysBetween(l, today) > half) { ids.Add(x.Id); chosen.Add(x.Id); rechecks++; }
        }
        return new RollingScanPlan(ids, slice, rows.Count(x => x.Last is null), rechecks, n, rows.Count);
    }

    public static string CycleWord(AutoScanFrequency f) => f switch { AutoScanFrequency.Weekly => "week", AutoScanFrequency.Monthly => "month", _ => "fortnight" };

    static string Day(DateOnly d) => d.ToDateTime(TimeOnly.MinValue).ToString("dddd d MMMM", Au);

    /// <summary>The status line under Auto scan.</summary>
    public static string StatusText(AutoScanSettings s, int active, AttentionScanHistory? lastRun, DateOnly today, Func<DateTimeOffset, DateOnly>? toLocal = null)
    {
        if (!s.On) return "Auto scan is off. Scan all active students still checks everyone when you press it.";
        toLocal ??= Local;
        var lastDay = lastRun is null ? (DateOnly?)null : toLocal(lastRun.FinishedUtc);
        var est = DailyEstimate(active, s.Frequency, today);
        var first = active > 0 ? $"about {est} students each weekday, every student checked each {CycleWord(s.Frequency)}" : $"every active student checked each {CycleWord(s.Frequency)}";
        var last = lastRun is null ? "Last run: not yet." : $"Last run: {Day(lastDay!.Value)}, {lastRun.Scanned} checked.";
        var next = NextRun(s, lastDay, today);
        return $"Rolling scan ({FrequencyName(s.Frequency)}): {first}. {last} Next run: {(next == today ? "today, the next time the Hub opens" : Day(next))}.";
    }

    public static string FrequencyName(AutoScanFrequency f) => f switch { AutoScanFrequency.Weekly => "Weekly", AutoScanFrequency.Monthly => "Monthly", _ => "Fortnightly" };
}

/// <summary>Link Exemplar email on the Profiling attention page (Frank, 6 Dec 2026 1:32pm). The dialog uses the same wording as Student
/// Reporting's Exemplar profiling email dialog and saves to the same record (<see cref="ExemplarOverrides"/>), so both stay in step.</summary>
public static class ProfilingAttentionLink
{
    public const string Button = "Link Exemplar email";
    public const string Title = "Exemplar profiling email";
    public const string Info = "Enter Exemplar Profiling email address associated to the student.";
    public const string PickOne = "Pick one student first (tick one row, or select one row with none ticked).";
    public const string Saved = "Exemplar profiling email saved for this student.";
    public const string Cleared = "Override cleared. Lookups will use the agreement email unless you save a profiling email again.";
    public const string SavedWhileScanning = "Exemplar profiling email saved for this student. A scan is running, so the student was not rechecked now. The email is used at the student's next check.";

    /// <summary>The student the button works on: the one ticked row, or with nothing ticked the one selected row. Null otherwise.</summary>
    public static T? Target<T>(IReadOnlyList<T> ticked, T? selected) where T : class => ticked.Count == 1 ? ticked[0] : ticked.Count == 0 ? selected : null;

    /// <summary>The email the dialog starts with: the saved Exemplar profiling email, else the agreement email.</summary>
    public static string Current(string? overrideEmail, string? agreementEmail) =>
        !string.IsNullOrWhiteSpace(overrideEmail) ? overrideEmail.Trim() : (agreementEmail ?? "").Trim();

    public static string SavedText(string email) => string.IsNullOrWhiteSpace(email) ? Cleared : Saved;
}
