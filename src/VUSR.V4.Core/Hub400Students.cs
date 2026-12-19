using System.Globalization;
using System.Text;

namespace VUSR.SharePoint.Core;

/// <summary>4.0.0 #47 (Frank 26 Nov 9:38pm): the built-in test student (3635697, UEE30820_TEST) is left out of the Apptrain completion
/// emails (single and bulk), Contracts ending soon, the employer panel and resit Student ID matching.</summary>
public static class TestStudentExclusion
{
    public static bool Excluded(string? studentId, string? blockGroup = null) => FrankTestStudent.IsTestStudent(studentId, blockGroup);
}

/// <summary>4.0.0 #27 (Frank 24 Nov 8:56pm): the Employer and training contract panel on Teacher Home and Student Units.</summary>
public static class EmployerContract
{
    public const int DefaultWindowDays = 90;
    public const string Title = "Employer and training contract";
    static readonly CultureInfo Au = CultureInfo.GetCultureInfo("en-AU");
    public static string D(DateTime? d) => d is { } x ? x.ToString("dd/MM/yyyy", Au) : "Not on file";

    /// <summary>The panel shows for a real student with an agreement. The test student never shows it.</summary>
    public static bool Shows(StudentProfile? p) => p is not null && !TestStudentExclusion.Excluded(p.StudentId, p.BlockGroupCode);

    public static int? DaysRemaining(StudentProfile p, DateTime today) => p.EpsilonEndDate is { } e ? (int)(e.Date - today.Date).TotalDays : null;

    public static string ContactName(StudentProfile p) => $"{p.EmployerGivenName} {p.EmployerSurname}".Trim();

    /// <summary>Label and value pairs in the order of mockup 01 (left column, then right column).</summary>
    public static IReadOnlyList<(string Label, string Value)> Lines(StudentProfile p) =>
    [
        ("Employer name", Or(p.EmployerName)), ("Contact name", Or(ContactName(p))), ("Phone", Or(p.EmployerContactPhone)), ("Email", Or(p.EmployerEmail)),
        ("Agreement status", Or(p.AgreementStatus)), ("Training contract start", D(p.EpsilonStartDate)), ("Training contract end", D(p.EpsilonEndDate)), ("ABN", Or(p.EmployerAbn)),
    ];
    static string Or(string s) => string.IsNullOrWhiteSpace(s) ? "Not on file" : s.Trim();

    /// <summary>The chip beside the title: "83 days remaining", "Ended 12 days ago" or empty when there is no end date.</summary>
    public static string Chip(StudentProfile p, DateTime today) => DaysRemaining(p, today) switch
    {
        null => "",
        < 0 and var n => $"Ended {-n} day{(n == -1 ? "" : "s")} ago",
        var n => $"{n} day{(n == 1 ? "" : "s")} remaining",
    };

    /// <summary>The amber note when the contract ends inside the window (and has not ended). Null otherwise.</summary>
    public static string? EndingSoonNote(StudentProfile p, DateTime today, int windowDays, int? outstandingCards)
    {
        if (DaysRemaining(p, today) is not { } n || n < 0 || n > windowDays) return null;
        var progress = new List<string>();
        if (p.NumberUnitsCompleted != "") progress.Add($"{p.NumberUnitsCompleted} units completed");
        if (p.CourseHoursCompleted != "") progress.Add($"{p.CourseHoursCompleted} course hours completed");
        if (outstandingCards is { } c) progress.Add($"{c} outstanding profiling card{(c == 1 ? "" : "s")}");
        return $"Contract ends within {windowDays} days. {n} day{(n == 1 ? "" : "s")} remaining." + (progress.Count > 0 ? " Progress: " + string.Join(", ", progress) + "." : "");
    }

    /// <summary>Finalise Training Contract Completion: the expiry date starts from the Epsilon End Date (editable).</summary>
    public static DateTime? ExpiryPrefill(StudentProfile? p) => p?.EpsilonEndDate;
}

/// <summary>4.0.0 #28 and #45: Apptrain "Add to completion list" emails, single and bulk. Settings and the send log live in the Hub.</summary>
public sealed record CompletionEmailOptions
{
    public string SingleSubject { get; init; } = CompletionEmail.DefaultSingleSubject;
    public string SingleBody { get; init; } = CompletionEmail.DefaultSingleBody;
    public string CombinedSubject { get; init; } = CompletionEmail.DefaultCombinedSubject;
    public string CombinedOpening { get; init; } = CompletionEmail.DefaultCombinedOpening;
    public string CombinedClosing { get; init; } = CompletionEmail.DefaultCombinedClosing;
    public IReadOnlyList<string> CombinedColumns { get; init; } = CompletionEmail.DefaultColumns;
    /// <summary>Frank 26 Nov 4:55pm: the window opens on One combined email by default.</summary>
    public bool DefaultCombined { get; init; } = true;
    public int CombinedLimit { get; init; } = 50;
    public int PerStudentConfirmAt { get; init; } = 10;
    /// <summary>The ONE shared Draft or Send setting (Owner and Managers set it). False means Create drafts.</summary>
    public bool Send { get; init; }
}

/// <summary>One send log record per student per send (Hub HubItems).</summary>
public sealed record CompletionSent(string StudentId, string Qualification, DateTime LastDay, DateTimeOffset SentUtc, string SentBy, string Mode, Guid BatchId, string Delivery)
{
    public string Line => $"Completion email sent {SentUtc.ToLocalTime():dd/MM/yyyy} by {SentBy}{(Delivery == CompletionEmail.Draft ? " (draft)" : "")}";
}

public sealed record CompletionStudent(StudentProfile Profile, string QualificationCode, string QualificationTitle, DateTime LastDay);

public sealed record CompletionMail(string To, string Cc, string Subject, string Body, IReadOnlyList<string> StudentIds);

public static class CompletionEmail
{
    public const string Single = "single", Combined = "combined", PerStudent = "per student", Draft = "draft", Sent = "sent";
    public const int MaxStudents = 100;
    public const string DefaultSingleSubject = "Add to completion list: {StudentName} ({StudentId})";
    public const string DefaultSingleBody = "Hello,\n\nPlease add the following student to the completion list.\n\nStudent: {StudentName} ({StudentId})\nQualification: {QualificationCode} {QualificationTitle}\nEmployer: {EmployerName}\nTraining contract: {TrainingContractStart} to {TrainingContractEnd}\nLast day of attendance: {LastDayOfAttendance}\n\nRequested by {TeacherName} ({TeacherEmail})";
    public const string DefaultCombinedSubject = "Add to completion list: {StudentCount} students ({BlockGroups})";
    public const string DefaultCombinedOpening = "Hello,\n\nPlease add the following {StudentCount} students to the completion list.";
    public const string DefaultCombinedClosing = "Requested by {TeacherName} ({TeacherEmail})";
    public static readonly IReadOnlyList<string> AllColumns = ["Student ID", "Student name", "Block group", "Qualification", "Employer", "Training contract", "Last day of attendance", "Student email"];
    public static readonly IReadOnlyList<string> DefaultColumns = AllColumns.Take(7).ToList();
    public static readonly IReadOnlyList<string> SingleTags = ["{StudentId}", "{StudentName}", "{QualificationCode}", "{QualificationTitle}", "{BlockGroup}", "{EmployerName}", "{TrainingContractStart}", "{TrainingContractEnd}", "{LastDayOfAttendance}", "{StudentEmail}", "{TeacherName}", "{TeacherEmail}", "{Today}"];
    public static readonly IReadOnlyList<string> CombinedTags = ["{StudentCount}", "{BlockGroups}", "{TeacherName}", "{TeacherEmail}", "{Today}"];
    public const string NotOnFile = "Not on file";
    static readonly CultureInfo Au = CultureInfo.GetCultureInfo("en-AU");
    static string D(DateTime d) => d.ToString("dd/MM/yyyy", Au);

    /// <summary>Why a student cannot be added, or null when every unit is ticked. Profiling is not checked. Letter-only students never qualify.</summary>
    public static string? WhyNot(StudentProfile? p, QualificationDefinition? q, bool letterOnly)
    {
        if (p is null || letterOnly) return "Letter-only student, no unit data.";
        if (TestStudentExclusion.Excluded(p.StudentId, p.BlockGroupCode)) return "Test student, never emailed.";
        var order = q is null ? CompletionRules.CorrectOrder : q.EffectiveCompletionOrder;
        if (order.Count == 0) return "No qualification on file for this student.";
        if (CompletionRules.Evaluate(p.UnitFlags, q) == UnitCompletionStatus.Completed) return null;
        var missing = order.Where(c => !(p.UnitFlags.TryGetValue(c, out var v) && v)).ToList();
        if (missing.Count == 0) return null;
        var names = string.Join(", ", missing.Take(3)) + (missing.Count > 3 ? $" and {missing.Count - 3} other{(missing.Count == 4 ? "" : "s")}" : "");
        return $"{missing.Count} unit{(missing.Count == 1 ? "" : "s")} not ticked: {names}";
    }
    public static string Ticked(StudentProfile p, QualificationDefinition? q)
    {
        var order = q is null ? CompletionRules.CorrectOrder : q.EffectiveCompletionOrder;
        var n = order.Count(c => p.UnitFlags.TryGetValue(c, out var v) && v);
        return n == order.Count ? "All units" : $"{n} of {order.Count}";
    }

    /// <summary>The last day of attendance can be today or earlier, never later.</summary>
    public static string? DateProblem(DateTime? d, DateTime today) => d is null ? "Pick the last day of attendance." : d.Value.Date > today.Date ? "The last day of attendance cannot be after today." : null;

    public static bool CanUse(bool ownerOrManager, bool ticked) => ownerOrManager || ticked;

    static string Fill(string template, IReadOnlyDictionary<string, string> v)
    {
        var sb = new StringBuilder(template ?? "");
        foreach (var (k, val) in v) sb.Replace(k, val);
        return sb.ToString();
    }
    static IReadOnlyDictionary<string, string> Values(CompletionStudent s, string teacher, string teacherEmail, DateTime today)
    {
        var p = s.Profile;
        string Or(string x) => string.IsNullOrWhiteSpace(x) ? NotOnFile : x.Trim();
        return new Dictionary<string, string>
        {
            ["{StudentId}"] = p.StudentId, ["{StudentName}"] = $"{p.GivenName} {p.FamilyName}".Trim(), ["{QualificationCode}"] = Or(s.QualificationCode),
            ["{QualificationTitle}"] = s.QualificationTitle, ["{BlockGroup}"] = Or(p.BlockGroupCode), ["{EmployerName}"] = Or(p.EmployerName),
            ["{TrainingContractStart}"] = p.EpsilonStartDate is { } a ? D(a) : NotOnFile, ["{TrainingContractEnd}"] = p.EpsilonEndDate is { } b ? D(b) : NotOnFile,
            ["{LastDayOfAttendance}"] = D(s.LastDay), ["{StudentEmail}"] = Or(p.PersonalEmail), ["{TeacherName}"] = teacher, ["{TeacherEmail}"] = teacherEmail, ["{Today}"] = D(today),
        };
    }

    /// <summary>Tags in a template that are not known. Save is refused while any is left.</summary>
    public static IReadOnlyList<string> UnknownTags(string text, IReadOnlyList<string> known) =>
        System.Text.RegularExpressions.Regex.Matches(text ?? "", @"\{[A-Za-z]+\}").Select(m => m.Value).Distinct().Where(t => !known.Contains(t)).ToList();

    /// <summary>The single student email (also used for each email in per student mode). The contract line is left out when dates are missing.</summary>
    public static CompletionMail ComposeSingle(CompletionEmailOptions o, string to, string cc, CompletionStudent s, string teacher, string teacherEmail, DateTime today)
    {
        var body = o.SingleBody;
        if (s.Profile.EpsilonStartDate is null && s.Profile.EpsilonEndDate is null)
            body = string.Join("\n", body.Split('\n').Where(l => !l.Contains("{TrainingContractStart}") && !l.Contains("{TrainingContractEnd}")));
        var v = Values(s, teacher, teacherEmail, today);
        return new(to, cc, Fill(o.SingleSubject, v), Fill(body, v), [s.Profile.StudentId]);
    }

    static string Cell(string column, IReadOnlyDictionary<string, string> v) => column switch
    {
        "Student ID" => v["{StudentId}"], "Student name" => v["{StudentName}"], "Block group" => v["{BlockGroup}"],
        "Qualification" => v["{QualificationCode}"], "Employer" => v["{EmployerName}"],
        "Training contract" => v["{TrainingContractStart}"] == NotOnFile && v["{TrainingContractEnd}"] == NotOnFile ? NotOnFile : $"{v["{TrainingContractStart}"]} to {v["{TrainingContractEnd}"]}",
        "Last day of attendance" => v["{LastDayOfAttendance}"], "Student email" => v["{StudentEmail}"], _ => "",
    };

    /// <summary>The combined email(s): one table of students, split into parts at the Settings limit ("Part 1 of 2" in the subject).</summary>
    public static IReadOnlyList<CompletionMail> ComposeCombined(CompletionEmailOptions o, string to, string cc, IReadOnlyList<CompletionStudent> students, string teacher, string teacherEmail, DateTime today)
    {
        var limit = Math.Max(1, o.CombinedLimit);
        var parts = students.Chunk(limit).ToList();
        var cols = o.CombinedColumns.Where(AllColumns.Contains).ToList();
        if (cols.Count == 0) cols = [.. DefaultColumns];
        var result = new List<CompletionMail>();
        for (var i = 0; i < parts.Count; i++)
        {
            var part = parts[i];
            var g = new Dictionary<string, string>
            {
                ["{StudentCount}"] = part.Length.ToString(CultureInfo.InvariantCulture),
                ["{BlockGroups}"] = string.Join(", ", part.Select(s => s.Profile.BlockGroupCode).Where(x => x != "").Distinct(StringComparer.OrdinalIgnoreCase)),
                ["{TeacherName}"] = teacher, ["{TeacherEmail}"] = teacherEmail, ["{Today}"] = D(today),
            };
            var sb = new StringBuilder();
            sb.AppendLine(Fill(o.CombinedOpening, g)).AppendLine();
            sb.AppendLine(string.Join(" | ", cols));
            foreach (var s in part) { var v = Values(s, teacher, teacherEmail, today); sb.AppendLine(string.Join(" | ", cols.Select(c => Cell(c, v)))); }
            sb.AppendLine().Append(Fill(o.CombinedClosing, g));
            var subject = Fill(o.CombinedSubject, g) + (parts.Count > 1 ? $" (Part {i + 1} of {parts.Count})" : "");
            result.Add(new(to, cc, subject, sb.ToString(), part.Select(s => s.Profile.StudentId).ToList()));
        }
        return result;
    }

    /// <summary>Table rows for the HTML version of the combined email (header first).</summary>
    public static IReadOnlyList<IReadOnlyList<string>> Table(CompletionEmailOptions o, IReadOnlyList<CompletionStudent> students, string teacher, string teacherEmail, DateTime today)
    {
        var cols = o.CombinedColumns.Where(AllColumns.Contains).ToList();
        var rows = new List<IReadOnlyList<string>> { cols };
        rows.AddRange(students.Select(s => (IReadOnlyList<string>)cols.Select(c => Cell(c, Values(s, teacher, teacherEmail, today))).ToList()));
        return rows;
    }

    /// <summary>Checks before a bulk send: more than 100 is refused, a per student run above the Settings limit needs an Are you sure.</summary>
    public static (string? Refuse, bool Confirm) BulkCheck(int count, bool combined, CompletionEmailOptions o) =>
        count == 0 ? ("Tick at least one student.", false)
        : count > MaxStudents ? ($"You can add up to {MaxStudents} students in one go. Run it again for the rest.", false)
        : (null, !combined && count > o.PerStudentConfirmAt);

    /// <summary>The main button text follows the shared Draft or Send setting. SAMPLE never emails.</summary>
    public static string ButtonText(CompletionEmailOptions o, int emails, bool sample) =>
        sample ? "Preview only (SAMPLE)" : o.Send ? $"Send {emails} email{(emails == 1 ? "" : "s")}" : $"Create {emails} draft{(emails == 1 ? "" : "s")}";

    /// <summary>The latest send for each student (both paths share one history).</summary>
    public static IReadOnlyDictionary<string, CompletionSent> Latest(IEnumerable<CompletionSent> log) =>
        log.GroupBy(x => StudentId.Normalize(x.StudentId)).ToDictionary(g => g.Key, g => g.OrderByDescending(x => x.SentUtc).First());

    /// <summary>Tick all who can be added: eligible students not sent yet. A student on the list twice is ticked once.</summary>
    public static IReadOnlyList<string> TickAll(IEnumerable<(string StudentId, string? WhyNot)> rows, IReadOnlyDictionary<string, CompletionSent> sent) =>
        rows.Where(r => r.WhyNot is null && !sent.ContainsKey(StudentId.Normalize(r.StudentId))).Select(r => StudentId.Normalize(r.StudentId)).Distinct().ToList();

    /// <summary>Students someone else sent since the window opened (the pre-send re-check).</summary>
    public static IReadOnlyList<string> SentMeanwhile(IEnumerable<string> ticked, IReadOnlyDictionary<string, CompletionSent> before, IReadOnlyDictionary<string, CompletionSent> now) =>
        ticked.Select(StudentId.Normalize).Where(id => now.TryGetValue(id, out var n) && (!before.TryGetValue(id, out var b) || b.SentUtc < n.SentUtc)).ToList();

    /// <summary>Log records for the emails that worked. Nothing is written for a failed draft or send.</summary>
    public static IReadOnlyList<CompletionSent> LogFor(IEnumerable<CompletionStudent> succeeded, string by, string mode, Guid batch, bool send, DateTimeOffset now) =>
        succeeded.Select(s => new CompletionSent(s.Profile.StudentId, s.QualificationCode, s.LastDay, now, by, mode, batch, send ? Sent : Draft)).ToList();
}

/// <summary>What the Hub tells Student Reporting about the students group, read each time it is needed.</summary>
public sealed record StudentsHost
{
    public int EndingSoonDays { get; init; } = EmployerContract.DefaultWindowDays;
    /// <summary>Owner, Managers or a ticked teacher may use the Apptrain email (single and bulk).</summary>
    public bool CanSendCompletion { get; init; }
    /// <summary>Owner, Managers and Admins see the Employer column, employer filter and Group by employer.</summary>
    public bool SeesEmployerList { get; init; }
    public CompletionEmailOptions CompletionEmail { get; init; } = new();
    public string TeacherName { get; init; } = "";
    public string TeacherEmail { get; init; } = "";
}
