using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace VUSR.SharePoint.Core;

/// <summary>4.0.0 Profiling attention (Frank, 6 Dec 2026 11:56am, EHA-72): one unit of one student, as the single-student Student Unit Report
/// shows it. Experience and Demonstration are the figures from Exemplar (null = N/A). Ticked is the tick the Student Unit Report shows.</summary>
public sealed record AttentionUnit(string Code, string Title, double? Experience, double? Demonstration, bool Ticked)
{
    /// <summary>A ticked unit below 100% Experience or Demonstration, using the rounded figure the report shows. N/A is never below.</summary>
    [JsonIgnore] public bool BelowFull => Ticked && (ExemplarProfilingAlert.IsBelowFull(Experience) || ExemplarProfilingAlert.IsBelowFull(Demonstration));
    [JsonIgnore] public string ExperienceText => ExemplarUnitProgressParser.FormatPercent(Experience);
    [JsonIgnore] public string DemonstrationText => ExemplarUnitProgressParser.FormatPercent(Demonstration);
}

public enum AttentionPriority { None = 0, Amber = 1, Red = 2, CouldntCheck = 3 }

/// <summary>4.0.0 Profiling attention: one student's saved scan result (one record per student, replaced by the next scan of that student).</summary>
public sealed record AttentionResult
{
    public string StudentId { get; init; } = "";
    public string GivenName { get; init; } = "";
    public string FamilyName { get; init; } = "";
    public string BlockGroup { get; init; } = "";
    public string Teacher { get; init; } = "";
    public string Employer { get; init; } = "";
    public string EmployerContact { get; init; } = "";
    public string EmployerEmail { get; init; } = "";
    public string StudentEmail { get; init; } = "";
    public string Qualification { get; init; } = "";
    /// <summary>4.0.0 (Frank, 6 Dec 2026, approved 7:45pm): the Exemplar qualification status (Active, Inactive, Completed or Withdrawn), from the
    /// qualification document the scan already reads. Blank when the check couldn't run (and in records saved before this field).</summary>
    public string ExemplarStatus { get; init; } = "";
    /// <summary>True when the Exemplar lookup succeeded (the "lookup successful" part of the alert rule).</summary>
    public bool Checked { get; init; }
    /// <summary>Why the student couldn't be checked (no names, emails or tokens).</summary>
    public string Error { get; init; } = "";
    public int? MissingWeeks { get; init; }
    public IReadOnlyList<AttentionUnit> Units { get; init; } = [];
    public DateTimeOffset CheckedUtc { get; init; }
    /// <summary>Cached for later scans so the Exemplar user search can be skipped.</summary>
    public string ExemplarUserId { get; init; } = "";
    /// <summary>True when the student's qualification ticks one of UEEEL0014, UEEEL0012 or UEEEL0039 (the qualification's three trigger units).</summary>
    public bool TriggerUnitTicked { get; init; }
    public Guid ScanId { get; init; }
    public int Requests { get; init; }
    /// <summary>Set when a later full scan no longer finds the student active. Kept (never deleted) but left off the list and totals.</summary>
    public bool Removed { get; init; }

    [JsonIgnore] public string Name => (GivenName + " " + FamilyName).Trim();
    [JsonIgnore] public int UnitsBelowFull => Units.Count(u => u.BelowFull);
    /// <summary>The units the Details panel lists: ticked units below 100% Experience or Demonstration, using the rounded figures (the same set as Units below 100%). Unticked units and N/A do not count. A ticked unit at 0% does.</summary>
    [JsonIgnore] public IReadOnlyList<AttentionUnit> UnitsRequiringAttention => Units.Where(u => u.BelowFull).ToList();
    [JsonIgnore] public AttentionPriority Priority => Removed ? AttentionPriority.None : ProfilingAttention.PriorityOf(this);
    [JsonIgnore] public bool OnList => Priority != AttentionPriority.None;
}

/// <summary>One completed scan, kept for the totals' change since last scan and the Scan history (second sheet of the Excel export).</summary>
public sealed record AttentionScanHistory
{
    public Guid ScanId { get; init; }
    public DateTimeOffset StartedUtc { get; init; }
    public DateTimeOffset FinishedUtc { get; init; }
    public string By { get; init; } = "";
    public string Machine { get; init; } = "";
    public bool Automatic { get; init; }
    public bool FailedOnly { get; init; }
    public bool Cancelled { get; init; }
    public int Checked { get; init; }
    public int OnList { get; init; }
    public int Red { get; init; }
    public int Amber { get; init; }
    public int CouldntCheck { get; init; }
    public int Requests { get; init; }
    /// <summary>4.0.0 rolling scan: students checked in this run (0 in records saved before the rolling scan).</summary>
    public int Scanned { get; init; }
    /// <summary>4.0.0 rolling scan: true for a daily rolling run (records saved before it read false).</summary>
    public bool Rolling { get; init; }
}

public enum AutoScanFrequency { Weekly, Fortnightly, Monthly }

/// <summary>Auto scan: a tick and the cycle, Weekly / Fortnightly (default) / Monthly. 4.0.0 rolling scan (Frank, 6 Dec 2026 1:25pm): the cycle is
/// how often every active student is checked, a slice each weekday (<see cref="RollingScan"/>). Saved settings carry over unchanged: On stays as
/// it was and Frequency becomes the cycle. Weekday is no longer used (it runs every weekday) but is kept so older records still read.</summary>
public sealed record AutoScanSettings
{
    public bool On { get; init; }
    public AutoScanFrequency Frequency { get; init; } = AutoScanFrequency.Fortnightly;
    public DayOfWeek Weekday { get; init; } = DayOfWeek.Monday;
}

/// <summary>The one-scan-at-a-time lock, shared by every PC through the same store.</summary>
public sealed record AttentionScanLock
{
    public string Token { get; init; } = "";
    public string Machine { get; init; } = "";
    public string By { get; init; } = "";
    public DateTimeOffset StartedUtc { get; init; }
    public DateTimeOffset HeartbeatUtc { get; init; }
    public bool Released { get; init; }
}

public sealed record AttentionTotals(int Checked, int OnList, int Red, int Amber, int CouldntCheck);

/// <summary>The main list's filters. ExemplarStatus: "" for All. Search: every word must appear in the name, ID, group or teacher.</summary>
public sealed record AttentionFilter(AttentionPriority? Priority = null, string Group = "", string Teacher = "", string Reason = "", string ExemplarStatus = "", string Search = "");

/// <summary>4.0.0 Profiling attention (Frank, 6 Dec 2026 11:56am, EHA-72): the rules for the list, its priorities, sort, filters, totals,
/// auto scan dates and the scan lock. The list uses <see cref="ExemplarProfilingAlert.ShouldShow"/>, the same rule as the red
/// EXEMPLAR PROFILING ALERT! on the Student Reporting main page, so the list and the single-student view always agree.</summary>
public static class ProfilingAttention
{
    public const string Key = "ProfilingAttention", Label = "Profiling attention";
    public const string RedLabel = "Immediate attention", AmberLabel = "Needs attention", GreyLabel = "Couldn't check";
    public const string ReasonMissingWeeks = "8 or more missing weeks", ReasonBelowFull = "Units below 100%", ReasonCouldntCheck = "Couldn't check";
    public static readonly IReadOnlyList<string> Reasons = [ReasonMissingWeeks, ReasonBelowFull, ReasonCouldntCheck];
    /// <summary>Teacher drop-down marker (teacher side, read only).</summary>
    public const string TeacherMarker = " (requires profiling attention)";
    public const string NoUnitsBelowFullText = "No units below 100%.";
    public const string PickStudentDetailsText = "Pick a student to see the units requiring attention.";
    public static readonly TimeSpan LockStaleAfter = TimeSpan.FromMinutes(20);
    public const string ActiveStatus = "Active";
    static readonly CultureInfo Au = CultureInfo.GetCultureInfo("en-AU");

    /// <summary>Active students only: Agreement Status = Active in SAR_AgreementsDetails.</summary>
    public static bool IsActive(StudentProfile? p) => p is not null && string.Equals(p.AgreementStatus?.Trim(), ActiveStatus, StringComparison.OrdinalIgnoreCase);

    /// <summary>The ticks the single-student Student Unit Report shows: its tick box codes from the student's unit flags, with the Authority
    /// to Sit overrides added (the same two calls StudentUnitsForm makes: WindowFlags, then UnitTickOverrides.Apply over its boxes).</summary>
    public static Dictionary<string, bool> WindowTicks(IReadOnlyDictionary<string, bool>? unitFlags, QualificationDefinition? q, IEnumerable<UnitTickOverride>? overrides)
    {
        var flags = AuthorityToSitPrecheck.WindowFlags(unitFlags, q);
        return UnitTickOverrides.Apply(flags, (overrides ?? []).Where(o => flags.ContainsKey(o.UnitCode)), out _);
    }

    /// <summary>The units requiring attention for the Details panel, in the saved order. The same rule the Profiling Correspondence email uses for Units requiring improvement from these saved figures (ticked, below 100%, rounded, N/A ignored, 0% included).</summary>
    public static IReadOnlyList<AttentionUnit> DetailsUnits(AttentionResult r) => r.UnitsRequiringAttention;

    public static ProfilingSnapshot Snapshot(AttentionResult r)
    {
        var units = r.Units.ToDictionary(u => u.Code, u => new UnitProfilingScores(u.Experience, u.Demonstration), StringComparer.OrdinalIgnoreCase);
        return new ProfilingSnapshot { Loaded = r.Checked, Units = units, AveragePercent = LeaGating.ComputeAveragePercent(units) };
    }

    public static Dictionary<string, bool> Flags(AttentionResult r) => r.Units.ToDictionary(u => u.Code, u => u.Ticked, StringComparer.OrdinalIgnoreCase);

    /// <summary>On the list: the same rule as EXEMPLAR PROFILING ALERT! (lookup successful AND (8+ missing weeks OR a ticked unit below 100%)).</summary>
    public static bool Shows(AttentionResult r) => ExemplarProfilingAlert.ShouldShow(r.Checked, r.MissingWeeks, Snapshot(r), Flags(r));

    /// <summary>Red = 8+ missing weeks, or one of UEEEL0014 / UEEEL0012 / UEEEL0039 ticked with a ticked unit below 100%. Amber = on the list
    /// for units below 100% only. Grey = couldn't check. None = not on the list.</summary>
    public static AttentionPriority PriorityOf(AttentionResult r)
    {
        if (!r.Checked) return AttentionPriority.CouldntCheck;
        if (!Shows(r)) return AttentionPriority.None;
        if (r.MissingWeeks >= ExemplarProfilingAlert.MissingWeeksThreshold) return AttentionPriority.Red;
        if (r.TriggerUnitTicked && ExemplarProfilingAlert.HasTickedUnitBelowFull(Snapshot(r), Flags(r))) return AttentionPriority.Red;
        return AttentionPriority.Amber;
    }

    public static string PriorityText(AttentionPriority p) => p switch
    {
        AttentionPriority.Red => RedLabel, AttentionPriority.Amber => AmberLabel, AttentionPriority.CouldntCheck => GreyLabel, _ => "",
    };

    public static IReadOnlyList<string> ReasonsOf(AttentionResult r)
    {
        if (!r.Checked) return [ReasonCouldntCheck];
        var list = new List<string>();
        if (r.MissingWeeks >= ExemplarProfilingAlert.MissingWeeksThreshold) list.Add(ReasonMissingWeeks);
        if (r.UnitsBelowFull > 0) list.Add(ReasonBelowFull);
        return list;
    }

    /// <summary>The list as it opens: red first, then most missing weeks, then most units below 100%, then name. Grey rows last.</summary>
    public static IReadOnlyList<AttentionResult> Listed(IEnumerable<AttentionResult> results) =>
        results.Where(r => r.OnList)
            .OrderBy(r => r.Priority == AttentionPriority.Red ? 0 : r.Priority == AttentionPriority.Amber ? 1 : 2)
            .ThenByDescending(r => r.MissingWeeks ?? -1)
            .ThenByDescending(r => r.UnitsBelowFull)
            .ThenBy(r => r.FamilyName, StringComparer.OrdinalIgnoreCase).ThenBy(r => r.GivenName, StringComparer.OrdinalIgnoreCase)
            .ToList();

    public static IReadOnlyList<AttentionResult> Filter(IEnumerable<AttentionResult> listed, AttentionFilter f) =>
        listed.Where(r => (f.Priority is null || r.Priority == f.Priority)
                          && (f.Group.Length == 0 || string.Equals(r.BlockGroup, f.Group, StringComparison.OrdinalIgnoreCase))
                          && (f.Teacher.Length == 0 || string.Equals(r.Teacher, f.Teacher, StringComparison.OrdinalIgnoreCase))
                          && (f.Reason.Length == 0 || ReasonsOf(r).Contains(f.Reason))
                          && (f.ExemplarStatus.Length == 0 || string.Equals(VUSR.SharePoint.Core.ExemplarStatus.Display(r.ExemplarStatus), f.ExemplarStatus, StringComparison.OrdinalIgnoreCase))
                          && ProfilingExceptions.Matches(f.Search, r.Name, r.StudentId, r.BlockGroup, r.Teacher))
            .ToList();

    public static AttentionTotals Totals(IEnumerable<AttentionResult> results)
    {
        var all = results.Where(r => !r.Removed).ToList();
        return new AttentionTotals(all.Count(r => r.Checked), all.Count(r => r.Priority is AttentionPriority.Red or AttentionPriority.Amber),
            all.Count(r => r.Priority == AttentionPriority.Red), all.Count(r => r.Priority == AttentionPriority.Amber), all.Count(r => !r.Checked));
    }

    public static AttentionTotals Totals(AttentionScanHistory h) => new(h.Checked, h.OnList, h.Red, h.Amber, h.CouldntCheck);

    /// <summary>"up 4 since last scan", "down 3 since last scan", "same as last scan", or "" with no earlier scan.</summary>
    public static string Change(int now, int? before) => before is not int b ? "" : now > b ? $"up {now - b} since last scan" : now < b ? $"down {b - now} since last scan" : "same as last scan";

    /// <summary>The two most recent completed full scans (newest first) give the change shown on the totals strip.</summary>
    public static (AttentionScanHistory? Latest, AttentionScanHistory? Previous) LastTwo(IEnumerable<AttentionScanHistory> history)
    {
        var done = history.Where(h => !h.Cancelled).OrderByDescending(h => h.FinishedUtc).ToList();
        return (done.ElementAtOrDefault(0), done.ElementAtOrDefault(1));
    }

    public static string When(DateTimeOffset utc) => utc.ToLocalTime().ToString("dddd d MMMM yyyy, h:mm tt", Au).Replace("AM", "am").Replace("PM", "pm");
    public static string Short(DateTimeOffset utc) => utc.ToLocalTime().ToString("d/MM/yy", Au);
    public static string LastCheckedText(DateTimeOffset? utc) => utc is { } u ? "Last checked: " + When(u) : "Last checked: never. Press Scan all active students to check.";

    // ---- auto scan ----

    /// <summary>4.0.0 rolling scan: due once each weekday (<see cref="RollingScan.IsDue"/>).</summary>
    public static bool IsDue(AutoScanSettings s, DateOnly? lastRun, DateOnly today) => RollingScan.IsDue(s, lastRun, today);

    public static string FrequencyText(AutoScanFrequency f) => f switch
    {
        AutoScanFrequency.Weekly => "Weekly (every student each week)", AutoScanFrequency.Monthly => "Monthly (every student each month)", _ => "Fortnightly (default, every student each fortnight)",
    };

    // ---- lock ----

    /// <summary>A lock another PC holds that is still fresh (heartbeat within <see cref="LockStaleAfter"/>). A released or stale lock is free.</summary>
    public static bool HeldByOther(AttentionScanLock? l, string myToken, DateTimeOffset nowUtc) =>
        l is { Released: false } && l.Token != myToken && nowUtc - l.HeartbeatUtc < LockStaleAfter;

    public static string LockMessage(AttentionScanLock l) =>
        $"A scan is already running on another PC (started {l.StartedUtc.ToLocalTime().ToString("h:mm tt", Au).ToLowerInvariant()} on {l.Machine}). This PC will use the results when that scan finishes. Nothing was started here.";

    // ---- teacher side (read only) ----

    /// <summary>The teacher's student drop-down text with the marker when the saved list has the student (red or amber).</summary>
    public static string Marked(string displayText, string studentId, IEnumerable<AttentionResult> listed) =>
        listed.Any(r => r.OnList && r.Priority != AttentionPriority.CouldntCheck && StudentId.Normalize(r.StudentId) == StudentId.Normalize(studentId))
            ? displayText + TeacherMarker : displayText;

    // ---- export ----

    public static readonly IReadOnlyList<string> ExportHeaders = ["Priority", "Student", "Student ID", "Exemplar status", "Group", "Teacher", "Employer", "Missing weeks", "Units below 100%", "Last checked", "Reason", "Units (Experience / Demonstration)"];
    public static readonly IReadOnlyList<string> HistoryHeaders = ["Scan finished", "By", "PC", "Automatic", "Failed only", "Checked", "On the list", "Red", "Amber", "Couldn't check", "Exemplar requests"];

    public static IReadOnlyList<string> ExportRow(AttentionResult r) =>
    [
        PriorityText(r.Priority), r.Name, r.StudentId, VUSR.SharePoint.Core.ExemplarStatus.Display(r.ExemplarStatus), r.BlockGroup, r.Teacher, r.Employer,
        r.Checked ? (r.MissingWeeks?.ToString(Au) ?? "") : "", r.Checked ? r.UnitsBelowFull.ToString(Au) : "", Short(r.CheckedUtc),
        string.Join(", ", ReasonsOf(r)),
        string.Join("; ", r.Units.Where(u => u.Ticked && (u.Experience.HasValue || u.Demonstration.HasValue)).Select(u => $"{u.Code} {u.ExperienceText} / {u.DemonstrationText}")),
    ];

    public static IReadOnlyList<string> HistoryRow(AttentionScanHistory h) =>
    [
        h.FinishedUtc.ToLocalTime().ToString("d/MM/yyyy h:mm tt", Au), h.By, h.Machine, h.Automatic ? "Yes" : "No", h.FailedOnly ? "Yes" : "No",
        h.Checked.ToString(Au), h.OnList.ToString(Au), h.Red.ToString(Au), h.Amber.ToString(Au), h.CouldntCheck.ToString(Au), h.Requests.ToString(Au),
    ];

    // ---- emails ----

    /// <summary>The bulk Create emails confirmation. Only Send automatically asks, and only with "Ask before sending more than one email" on
    /// (the existing option). Drafts never ask. Generic wording, no names.</summary>
    public static string? ConfirmText(bool sendAutomatically, bool askBeforeMoreThanOne, int count) =>
        sendAutomatically && askBeforeMoreThanOne && count > 1 ? $"Send {count} profiling emails now?" : null;

    internal static readonly JsonSerializerOptions Json = new() { Converters = { new JsonStringEnumConverter() } };
}
