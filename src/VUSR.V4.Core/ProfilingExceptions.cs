using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace VUSR.SharePoint.Core;

/// <summary>4.0.0 Profiling attention, Exemplar status (Frank, 6 Dec 2026 6:41pm, approved 7:45pm): the student's Exemplar qualification status.
/// It is the "status" field of GET /api/v1/users/{id}/qualifications/{qualificationId}, the document the scan already reads for the unit figures,
/// so no extra Exemplar call is made. Exemplar's values are ACTIVE, INACTIVE, COMPLETED and WITHDRAWN (live captures showed ACTIVE and WITHDRAWN;
/// the API's update allow-list has all four). It is not the Agreement Status: the scan still lists only students whose Agreement Status is Active.</summary>
public static class ExemplarStatus
{
    public const string Active = "Active", Inactive = "Inactive", Completed = "Completed", Withdrawn = "Withdrawn";
    public const string Header = "Exemplar status";
    /// <summary>The filter's choices after All, one for each status Exemplar returns.</summary>
    public static readonly IReadOnlyList<string> Options = [Active, Inactive, Completed, Withdrawn];

    /// <summary>The shown text: ACTIVE becomes Active. Blank stays blank (the check couldn't run). Any other value is shown in title case.</summary>
    public static string Display(string? raw)
    {
        var s = (raw ?? "").Trim();
        if (s.Length == 0) return "";
        foreach (var o in Options) if (string.Equals(o, s, StringComparison.OrdinalIgnoreCase)) return o;
        return CultureInfo.GetCultureInfo("en-AU").TextInfo.ToTitleCase(s.ToLowerInvariant());
    }

    /// <summary>The top-level "status" of the single qualification document. Blank when missing or not text.</summary>
    public static string FromQualificationDocument(JsonElement doc) =>
        doc.ValueKind == JsonValueKind.Object && doc.TryGetProperty("status", out var s) && s.ValueKind == JsonValueKind.String ? s.GetString() ?? "" : "";
}

/// <summary>One review of a profiling exception: made each time an exception is created or renewed. Outcome is blank while it is in force.</summary>
public sealed record ProfilingReview
{
    public DateTimeOffset WhenUtc { get; init; }
    public string By { get; init; } = "";
    public string Reason { get; init; } = "";
    public DateOnly? ReviewDate { get; init; }
    /// <summary>"" while in force, then <see cref="ProfilingExceptions.OutcomeCleared"/>, <see cref="ProfilingExceptions.OutcomeReturned"/> or
    /// <see cref="ProfilingExceptions.OutcomeRemoved"/>.</summary>
    public string Outcome { get; init; } = "";
    public DateTimeOffset? EndedUtc { get; init; }
    public string EndedBy { get; init; } = "";
}

/// <summary>One student's profiling exception record, kept for good (one per student, keyed by student ID). Active while the exception is in
/// force. History holds every review, so the Reviews count is kept after an exception ends.</summary>
public sealed record ProfilingException
{
    public string StudentId { get; init; } = "";
    public string Name { get; init; } = "";
    public bool Active { get; init; }
    public string Reason { get; init; } = "";
    public string By { get; init; } = "";
    public DateTimeOffset WhenUtc { get; init; }
    public DateOnly? ReviewDate { get; init; }
    public IReadOnlyList<ProfilingReview> History { get; init; } = [];

    [JsonIgnore] public int Reviews => History.Count;
}

/// <summary>4.0.0 Profiling attention exceptions (Frank, 6 Dec 2026, t4201u to t4209u, approved 7:45pm). The Owner, every Manager and Admins
/// with Can make profiling exceptions in Users can acknowledge a student on the list as an exception (reason required, review date optional,
/// blank means until removed). The student moves to the Exceptions tab and, until the review date passes, is left out of the main list, the
/// totals, the teacher marker, EXEMPLAR PROFILING ALERT!, Profiling Correspondence (teacher emails and counts) and the ending-soon
/// outstanding profiling cards wording. After the review date the next scan re-checks them: no longer meeting the rule clears the exception,
/// otherwise they go back on the list.</summary>
public static class ProfilingExceptions
{
    public const string TabList = "On the list", TabExceptions = "Exceptions";
    public const string Acknowledge = "Acknowledge", Remove = "Remove acknowledgement", ViewHistory = "View history";
    public const string DialogTitle = "Acknowledge profiling attention", HistoryTitle = "Review history";
    public const string ToggleLabel = "Can make profiling exceptions";
    public const string ToggleNote = "Only for Admins, apart from page access. The Owner and every Manager can always make exceptions. " +
        "An Admin with Profiling attention but without this tick can open the Exceptions tab but cannot add or remove exceptions.";
    public const string ViewOnlyText = "You can view exceptions. You need Can make profiling exceptions to add or remove them.";
    public const string SearchPlaceholder = "Search name, ID, group or teacher";
    public const string OutcomeActive = "Active", OutcomeCleared = "Cleared", OutcomeReturned = "Returned to the list", OutcomeRemoved = "Removed";
    public const string ReasonRequired = "Enter a reason. It is required.";
    public const string ReviewDateInPast = "Pick a review date after today, or leave it blank to keep the exception until it is removed.";
    public const int ReasonMax = 500;
    public const string DialogIntro = "This student will move to the Exceptions tab. Until the review date passes, they will not show as outstanding profiling, " +
        "or as a profiling-attention flag, anywhere teachers look (the Student Reporting list, EXEMPLAR PROFILING ALERT!, teacher emails and counts).";
    public const string DialogHint = "When this date passes, the next scan re-checks the student. If they no longer meet the attention rule, the exception clears " +
        "and they leave both lists. If they still meet it, they go back on the main list and into teacher emails. Leave blank to keep the exception until it is removed. " +
        "Your name and the time are recorded automatically.";
    public const string EmailBlockedText = "This student has a profiling exception until the review date, so no Profiling Correspondence is made for them.";
    public const string HistoryIntro = "Each time an exception is created or renewed, the count goes up by one. The count is kept after an exception ends.";
    static readonly CultureInfo Au = CultureInfo.GetCultureInfo("en-AU");

    /// <summary>In force today: active, and the review date (if any) has not passed. The review date day itself still counts.</summary>
    public static bool InForce(ProfilingException? e, DateOnly today) => e is { Active: true } && (e.ReviewDate is not { } d || today <= d);

    /// <summary>Active but its review date has passed: the next scan of the student re-checks them.</summary>
    public static bool ReviewDue(ProfilingException? e, DateOnly today) => e is { Active: true, ReviewDate: { } d } && today > d;

    /// <summary>Student IDs (normalised) with an exception in force today.</summary>
    public static IReadOnlySet<string> InForceIds(IEnumerable<ProfilingException> all, DateOnly today) =>
        all.Where(e => InForce(e, today)).Select(e => StudentId.Normalize(e.StudentId)).ToHashSet(StringComparer.Ordinal);

    public static bool IsExcepted(IReadOnlySet<string> inForce, string studentId) => inForce.Contains(StudentId.Normalize(studentId));

    /// <summary>The saved results without students whose exception is in force. Used for the main list, totals, the teacher marker and emails.</summary>
    public static IReadOnlyList<AttentionResult> WithoutInForce(IEnumerable<AttentionResult> results, IReadOnlySet<string> inForce) =>
        results.Where(r => !inForce.Contains(StudentId.Normalize(r.StudentId))).ToList();

    /// <summary>Who may add or remove exceptions: the Owner, every Manager, and Admins with the Users tick. Everyone else who can open the page views only.</summary>
    public static bool CanMake(bool isOwner, bool isManager, bool isAdmin, bool adminTick) => isOwner || isManager || (isAdmin && adminTick);

    /// <summary>Reason required (trimmed, at most <see cref="ReasonMax"/> characters). A review date must be after today.</summary>
    public static string? Problem(string? reason, DateOnly? reviewDate, DateOnly today)
    {
        var r = (reason ?? "").Trim();
        if (r.Length == 0) return ReasonRequired;
        if (r.Length > ReasonMax) return $"Keep the reason to {ReasonMax} characters or fewer.";
        if (reviewDate is { } d && d <= today) return ReviewDateInPast;
        return null;
    }

    /// <summary>Creates or renews the exception: one more review in the history. An exception still in force is not renewed (null).
    /// An active exception whose review date has passed (back on the list, not yet re-checked) is closed as returned to the list first.</summary>
    public static ProfilingException? Create(ProfilingException? existing, string studentId, string name, string reason, DateOnly? reviewDate, string by, DateTimeOffset nowUtc, DateOnly today)
    {
        if (Problem(reason, reviewDate, today) is not null) return null;
        if (InForce(existing, today)) return null;
        var history = (existing?.History ?? []).ToList();
        if (existing is { Active: true }) history = Close(history, OutcomeReturned, nowUtc, "");
        history.Add(new ProfilingReview { WhenUtc = nowUtc, By = by, Reason = reason.Trim(), ReviewDate = reviewDate });
        return new ProfilingException
        {
            StudentId = StudentId.Normalize(studentId), Name = name, Active = true, Reason = reason.Trim(), By = by, WhenUtc = nowUtc, ReviewDate = reviewDate,
            History = history,
        };
    }

    /// <summary>Remove acknowledgement: the exception ends now (outcome Removed). The history and the Reviews count stay.</summary>
    public static ProfilingException? End(ProfilingException? existing, string by, DateTimeOffset nowUtc) =>
        existing is not { Active: true } ? null : existing with { Active = false, History = Close(existing.History.ToList(), OutcomeRemoved, nowUtc, by) };

    /// <summary>The review-date re-check: a fresh scan result for a student whose review date has passed, checked after that date. Still meeting
    /// the rule (red or amber): back on the list. Checked and no longer meeting it: cleared. Couldn't check, or a result from before the date
    /// passed: no change yet (null).</summary>
    public static ProfilingException? ReCheck(ProfilingException? existing, AttentionResult fresh, DateOnly today, Func<DateTimeOffset, DateOnly>? toLocal = null)
    {
        if (!ReviewDue(existing, today) || fresh.Removed || !fresh.Checked) return null;
        toLocal ??= RollingScan.Local;
        if (toLocal(fresh.CheckedUtc) <= existing!.ReviewDate!.Value) return null;
        var outcome = fresh.Priority is AttentionPriority.Red or AttentionPriority.Amber ? OutcomeReturned : OutcomeCleared;
        return existing with { Active = false, History = Close(existing.History.ToList(), outcome, fresh.CheckedUtc, "") };
    }

    static List<ProfilingReview> Close(List<ProfilingReview> history, string outcome, DateTimeOffset whenUtc, string by)
    {
        for (var i = history.Count - 1; i >= 0; i--)
            if (history[i].Outcome.Length == 0) { history[i] = history[i] with { Outcome = outcome, EndedUtc = whenUtc, EndedBy = by }; break; }
        return history;
    }

    /// <summary>The outcome shown in View history: Active for the review in force, otherwise its outcome.</summary>
    public static string OutcomeText(ProfilingReview r) => r.Outcome.Length == 0 ? OutcomeActive : r.Outcome;

    public static string DateText(DateOnly? d) => d is { } x ? x.ToString("d MMMM yyyy", Au) : "Until removed";
    public static string WhenShort(DateTimeOffset utc) => utc.ToLocalTime().ToString("ddd d MMM h:mm tt", Au).Replace("AM", "am").Replace("PM", "pm");
    public static string WhenLong(DateTimeOffset utc) => utc.ToLocalTime().ToString("d MMM yyyy h:mm tt", Au).Replace("AM", "am").Replace("PM", "pm");

    /// <summary>Details text for an exception: reason, who and when, and the review date.</summary>
    public static string DetailsText(ProfilingException e) =>
        $"Reason: {e.Reason}\nBy {e.By}, {ProfilingAttention.When(e.WhenUtc)}. Review date: {DateText(e.ReviewDate)}.";

    public static string ReviewsText(int reviews) => $"Reviews: {reviews}." + (reviews > 0 ? " The count is kept after an exception ends." : "");

    /// <summary>Search on both lists: every word typed must appear in the student's name, student ID, block group or teacher (any case).</summary>
    public static bool Matches(string? search, string name, string studentId, string group, string teacher)
    {
        var words = (search ?? "").Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        if (words.Length == 0) return true;
        var hay = string.Join(" ", name, studentId, StudentId.Normalize(studentId), group, teacher);
        return words.All(w => hay.Contains(w, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>The Exceptions tab rows: exceptions in force, with the student's saved result (for group and teacher), searched, newest first.</summary>
    public static IReadOnlyList<(ProfilingException E, AttentionResult? R)> Tab(IEnumerable<ProfilingException> all, IEnumerable<AttentionResult> results, DateOnly today, string? search = null)
    {
        var map = results.GroupBy(r => StudentId.Normalize(r.StudentId), StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.Last(), StringComparer.Ordinal);
        return all.Where(e => InForce(e, today))
            .Select(e => (E: e, R: map.GetValueOrDefault(StudentId.Normalize(e.StudentId))))
            .Where(x => Matches(search, x.R?.Name is { Length: > 0 } n ? n : x.E.Name, x.E.StudentId, x.R?.BlockGroup ?? "", x.R?.Teacher ?? ""))
            .OrderByDescending(x => x.E.WhenUtc).ToList();
    }

    /// <summary>The rolling scan also re-checks active students whose review date has passed, so the re-check happens at the next weekday scan.</summary>
    public static IReadOnlyList<string> WithReviewsDue(IEnumerable<string> planned, IEnumerable<ProfilingException> all, IEnumerable<string> activeIds, DateOnly today)
    {
        var active = activeIds.Select(StudentId.Normalize).ToHashSet(StringComparer.Ordinal);
        var list = planned.Select(StudentId.Normalize).ToList();
        var seen = list.ToHashSet(StringComparer.Ordinal);
        foreach (var e in all.Where(e => ReviewDue(e, today)))
        {
            var id = StudentId.Normalize(e.StudentId);
            if (active.Contains(id) && seen.Add(id)) list.Add(id);
        }
        return list;
    }

    public static readonly IReadOnlyList<string> ExportHeaders = ["Student", "Student ID", "Reason", "Who", "When", "Review date", "Reviews"];
    public static IReadOnlyList<string> ExportRow(ProfilingException e, AttentionResult? r) =>
        [r?.Name is { Length: > 0 } n ? n : e.Name, e.StudentId, e.Reason, e.By, WhenLong(e.WhenUtc), DateText(e.ReviewDate), e.Reviews.ToString(Au)];

    /// <summary>The ending-soon note's outstanding profiling cards: left out for a student with an exception in force.</summary>
    public static int? CardsForTeacher(int? outstandingCards, bool excepted) => excepted ? null : outstandingCards;
}
