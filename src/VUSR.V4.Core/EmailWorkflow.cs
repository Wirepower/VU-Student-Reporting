using System.Globalization;
using System.Text;

namespace VUSR.SharePoint.Core;

public sealed record NoticeInput
{
    public string Subject { get; set; } = "";
    public string TeacherName { get; set; } = "";
    public string TeacherEmail { get; set; } = "";
    public string ReportingDateText { get; set; } = "";
    public string ReportingTimeText { get; set; } = "";
    public string AttendancePunctuality { get; set; } = "";
    public string ClassroomEngagement { get; set; } = "";
    public string CourseProgression { get; set; } = "";
    public string UnitCode { get; set; } = "";
    public string UnitTitle { get; set; } = "";
    public string CompetentStatus { get; set; } = "";
    public string Notes { get; set; } = "";
    public string? TotalSchoolDays { get; set; }
    public string EmailedStudent { get; set; } = "";
    public string RangStudent { get; set; } = "";
    public string OtherContact { get; set; } = "";
    public string OtherContactText { get; set; } = "";
    public string? ProfilingSummaryHtml { get; set; }
    public string VersionText { get; set; } = AppVersion.Current;
}

public enum NoticeSideEffect
{
    None,
    TermOrYearlyReset,
    Absent,
    LateArrival,
    EarlyDeparture
}

public sealed class ValidationResult
{
    public bool Ok => MissingFields.Count == 0;
    public List<string> MissingFields { get; } = new();

    public string Message =>
        MissingFields.Count == 0
            ? ""
            : "Please fill the following fields:" + Environment.NewLine +
              string.Join(Environment.NewLine, MissingFields.Select(f => "- " + f));
}

public sealed class EmailSettingsAddresses
{
    public string Admin { get; init; } = "";
    public string Apptrain { get; init; } = "";
    public string Trades { get; init; } = "";
    public string AdminCc { get; init; } = "";
    public string ApptrainCc { get; init; } = "";
    public string TradesCc { get; init; } = "";
}

public sealed class ComposeResult
{
    public bool Succeeded { get; init; }
    public bool NeedsLastReportDate { get; init; }
    public string Message { get; init; } = "";
    public ValidationResult Validation { get; init; } = new();
    public MailDraft? Draft { get; init; }
    public NoticeSideEffect SideEffect { get; init; }
    public string HtmlBody { get; init; } = "";
}

/// <summary>v3.2 Main Submit validation labels (including the existing typo and Late/Early "- Date" wording).</summary>
public static class NoticeValidation
{
    public static readonly IReadOnlyList<string> CanonicalSubjects = SharePointSchema.DefaultEmailSubjects;

    public static bool IsTermOrYearly(string subject) =>
        subject is "Student Term Progress Report" or "Yearly Student Report";

    public static ValidationResult Validate(string subject, NoticeInput input)
    {
        var result = new ValidationResult();
        void Need(bool missing, string label)
        {
            if (missing) result.MissingFields.Add(label);
        }

        var subj = subject ?? "";
        switch (subj)
        {
            case "Student Term Progress Report":
            case "Yearly Student Report":
                Need(string.IsNullOrWhiteSpace(subj), "Email Subject");
                Need(string.IsNullOrWhiteSpace(input.TeacherName), "Teacher");
                Need(string.IsNullOrWhiteSpace(input.ReportingDateText), "Date");
                Need(string.IsNullOrWhiteSpace(input.AttendancePunctuality), "Attendance/Puncuality");
                Need(string.IsNullOrWhiteSpace(input.ClassroomEngagement), "Class Room Engagement");
                Need(string.IsNullOrWhiteSpace(input.CourseProgression), "Course Progression");
                break;
            case "2 Week Intention Letter":
            case "4 Week Intention Letter":
            case "Student Behaviour Notice":
            case "Absent Notice":
            case "Student Investigation":
            case "Class Commencement Reminder":
                Need(string.IsNullOrWhiteSpace(subj), "Email Subject");
                Need(string.IsNullOrWhiteSpace(input.TeacherName), "Teacher");
                Need(string.IsNullOrWhiteSpace(input.ReportingDateText), "Date");
                break;
            case "Course Withdraw Notice":
            case "Overdue Fees - Warning":
            case "Overdue Fees - Sanction":
                Need(string.IsNullOrWhiteSpace(subj), "Email Subject");
                Need(string.IsNullOrWhiteSpace(input.TeacherName), "Teacher");
                break;
            case "Unit Withdraw Notice":
                Need(string.IsNullOrWhiteSpace(subj), "Email Subject");
                Need(string.IsNullOrWhiteSpace(input.TeacherName), "Teacher");
                Need(string.IsNullOrWhiteSpace(input.ReportingDateText), "Date");
                Need(string.IsNullOrWhiteSpace(input.UnitCode), "Unit");
                break;
            case "Late Arrival Notice":
            case "Early Departure Notice":
                Need(string.IsNullOrWhiteSpace(subj), "Email Subject");
                Need(string.IsNullOrWhiteSpace(input.TeacherName), "Teacher");
                Need(string.IsNullOrWhiteSpace(input.ReportingDateText), "Date");
                Need(string.IsNullOrWhiteSpace(input.ReportingTimeText), "Date");
                break;
            case "Student Unit Report":
                Need(string.IsNullOrWhiteSpace(subj), "Email Subject");
                Need(string.IsNullOrWhiteSpace(input.TeacherName), "Teacher");
                Need(string.IsNullOrWhiteSpace(input.ReportingDateText), "Date");
                Need(string.IsNullOrWhiteSpace(input.UnitCode), "Unit");
                Need(string.IsNullOrWhiteSpace(input.CompetentStatus), "Pass/Fail");
                break;
            case "Sent Back to Work Notice":
                Need(string.IsNullOrWhiteSpace(subj), "Email Subject");
                Need(string.IsNullOrWhiteSpace(input.TeacherName), "Teacher");
                Need(string.IsNullOrWhiteSpace(input.ReportingDateText), "Date");
                Need(string.IsNullOrWhiteSpace(input.ReportingTimeText), "Time");
                Need(string.IsNullOrWhiteSpace(input.Notes), "Notes");
                break;
            default:
                // Exemplar Profiling Outstanding Alert, and any extra template: no extra required fields in v3.2's Select Case.
                break;
        }

        return result;
    }

    public static NoticeDisplay DisplayFor(string subject) => NoticeDisplay.For(subject);

    /// <summary>
    /// Whether every required field for the current template is filled. Teacher, block group,
    /// student and notice type are always required. Every other visible input for that
    /// template is required except Notes, which is optional. Used to show or hide Submit
    /// (and Student Investigation) on Teacher Home.
    /// </summary>
    public static bool HasRequiredInputs(string? subject, NoticeInput input, bool blockSelected, bool studentSelected)
    {
        if (string.IsNullOrWhiteSpace(subject) || !blockSelected || !studentSelected) return false;
        input ??= new NoticeInput();
        if (string.IsNullOrWhiteSpace(input.TeacherName)) return false;
        var display = NoticeDisplay.For(subject);
        if (display.Date && string.IsNullOrWhiteSpace(input.ReportingDateText)) return false;
        if (display.Time && string.IsNullOrWhiteSpace(input.ReportingTimeText)) return false;
        if (display.Attendance && string.IsNullOrWhiteSpace(input.AttendancePunctuality)) return false;
        if (display.Engagement && string.IsNullOrWhiteSpace(input.ClassroomEngagement)) return false;
        if (display.Progression && string.IsNullOrWhiteSpace(input.CourseProgression)) return false;
        if (display.Unit && string.IsNullOrWhiteSpace(input.UnitCode) && string.IsNullOrWhiteSpace(input.UnitTitle)) return false;
        if (display.Competent && string.IsNullOrWhiteSpace(input.CompetentStatus)) return false;
        return true;
    }

    public static bool CanShowSubmit(string? subject, NoticeInput input, bool blockSelected, bool studentSelected) =>
        NoticeDisplay.For(subject ?? "").Submit && HasRequiredInputs(subject, input, blockSelected, studentSelected);

    public static bool CanShowInvestigation(string? subject, NoticeInput input, bool blockSelected, bool studentSelected) =>
        NoticeDisplay.For(subject ?? "").Investigation && HasRequiredInputs(subject, input, blockSelected, studentSelected);


    public static NoticeSideEffect SideEffectFor(string subject) => subject switch
    {
        "Student Term Progress Report" or "Yearly Student Report" => NoticeSideEffect.TermOrYearlyReset,
        "Absent Notice" => NoticeSideEffect.Absent,
        "Late Arrival Notice" => NoticeSideEffect.LateArrival,
        "Early Departure Notice" => NoticeSideEffect.EarlyDeparture,
        _ => NoticeSideEffect.None
    };
}

/// <summary>Which notice controls v3.2 DisplayMode shows for a subject.</summary>
public sealed class NoticeDisplay
{
    public bool Date { get; init; }
    public bool Attendance { get; init; }
    public bool Engagement { get; init; }
    public bool Progression { get; init; }
    public bool Time { get; init; }
    public bool Unit { get; init; }
    public bool Competent { get; init; }
    public bool Notes { get; init; }
    public bool Submit { get; init; }
    public bool Investigation { get; init; }
    public bool Counters { get; init; }
    public bool Reallocation { get; init; }
    public bool TimeHint { get; init; }
    public string DateLabel { get; init; } = "Date of Occurence:";
    public string DateKind { get; init; } = "";

    public static NoticeDisplay Hidden { get; } = new() { Notes = false, Submit = false };

    public static NoticeDisplay Idle { get; } = new() { Counters = true };

    public static NoticeDisplay For(string subject) => subject switch
    {
        "" => Idle,
        "Student Term Progress Report" or "Yearly Student Report" =>
            new() { Date = true, Attendance = true, Engagement = true, Progression = true, Notes = true, Submit = true, Counters = true, DateKind = "Occurence", DateLabel = "Date of Occurence:" },
        "2 Week Intention Letter" or "4 Week Intention Letter" or "Student Behaviour Notice" or "Absent Notice" =>
            new() { Date = true, Notes = true, Submit = true, Counters = true, Reallocation = true, DateKind = "Occurence", DateLabel = "Date of Occurence:" },
        "Course Withdraw Notice" or "Overdue Fees - Warning" or "Overdue Fees - Sanction" or "Exemplar Profiling Outstanding Alert" =>
            new() { Notes = true, Submit = true, Counters = true, Reallocation = true },
        "Unit Withdraw Notice" =>
            new() { Date = true, Unit = true, Notes = true, Submit = true, Counters = true, Reallocation = true, DateKind = "Occurence", DateLabel = "Date of Occurence:" },
        "Class Commencement Reminder" =>
            new() { Date = true, Unit = true, Notes = true, Submit = true, Counters = true, Reallocation = true, DateKind = "Commencement", DateLabel = "Class Commencement Date:" },
        "Late Arrival Notice" =>
            new() { Date = true, Time = true, TimeHint = true, Notes = true, Submit = true, Counters = true, Reallocation = true, DateKind = "Late", DateLabel = "Date of Late Arrival:" },
        "Early Departure Notice" =>
            new() { Date = true, Time = true, TimeHint = true, Notes = true, Submit = true, Counters = true, Reallocation = true, DateKind = "Early", DateLabel = "Date of Early Departure:" },
        "Sent Back to Work Notice" =>
            new() { Date = true, Time = true, TimeHint = true, Notes = true, Submit = true, Counters = true, Reallocation = true, DateKind = "Occurence", DateLabel = "Date of Occurence:" },
        "Student Unit Report" =>
            new() { Date = true, Unit = true, Competent = true, Notes = true, Submit = true, Counters = true, Reallocation = true, DateKind = "Occurence", DateLabel = "Date of Occurence:" },
        "Student Investigation" =>
            new() { Date = true, Investigation = true, Counters = true, Reallocation = true, DateKind = "Occurence", DateLabel = "Date of Occurence:" },
        // 4.0.0 (Frank 6 Dec 12:11pm): Profiling Correspondence from Teacher Home has its own wording and units list, so no Notes box.
        ProfilingCorrespondence.TemplateTitle => new() { Submit = true, Counters = true },
        _ => new() { Notes = true, Submit = true, Counters = true }
    };
}

public static class EmailTemplateEngine
{
    public static readonly CultureInfo DateCulture = CultureInfo.GetCultureInfo("en-AU");
    public const string LongDateFormat = "dddd, dd MMMM, yyyy";

    public static string FormatLongDate(DateTime date) => date.ToString(LongDateFormat, DateCulture);

    public static string Fill(
        string template,
        StudentProfile student,
        NoticeInput input,
        DateTime? lastStudentReportDate,
        int? yearlyAbsent = null,
        int? yearlyLate = null,
        int? yearlyEarly = null)
    {
        var today = FormatLongDate(DateTime.Today);
        var last = lastStudentReportDate.HasValue
            ? FormatLongDate(lastStudentReportDate.Value)
            : today;

        var ya = yearlyAbsent ?? student.YearlyAbsent;
        var yl = yearlyLate ?? student.YearlyLateArrival;
        var ye = yearlyEarly ?? student.YearlyEarlyDeparture;
        var values = new List<KeyValuePair<string, string?>>
        {
            new("[employerFirstname]", student.EmployerGivenName),
            new("[employerSurname]", student.EmployerSurname),
            new("[employerBusinessName]", student.EmployerName),
            new("[studentFirstname]", student.GivenName),
            new("[studentSurname]", student.FamilyName),
            new("[LastStudentReportDate]", last),
            new("[Todaydate]", today),
            new("[AttPun]", input.AttendancePunctuality),
            new("[ClassRoomEngagement]", input.ClassroomEngagement),
            new("[CourseProg]", input.CourseProgression),
            new("[AbsentLog]", student.Absent.ToString(CultureInfo.InvariantCulture)),
            new("[LateLog]", student.LateArrival.ToString(CultureInfo.InvariantCulture)),
            new("[EarlyLog]", student.EarlyDeparture.ToString(CultureInfo.InvariantCulture)),
            new("[Notes]", input.Notes),
            new("[TeacherName]", input.TeacherName),
            new("[TeacherEmail]", input.TeacherEmail),
            new("[ReportingTime]", input.ReportingTimeText),
            new("[ReportingDate]", input.ReportingDateText),
            new("[UnitCode]", input.UnitCode),
            new("[UnitTitle]", input.UnitTitle),
            new("[studentID]", student.StudentId),
            new("[EmailedStudent]", input.EmailedStudent),
            new("[RangStudent]", input.RangStudent),
            new("[OtherContact]", input.OtherContact),
            new("[OtherContactText]", input.OtherContactText),
            new("[YearlyEarlyLog]", ye.ToString(CultureInfo.InvariantCulture)),
            new("[YearlyAbsentLog]", ya.ToString(CultureInfo.InvariantCulture)),
            new("[YearlyLateLog]", yl.ToString(CultureInfo.InvariantCulture))
        };
        if (!string.IsNullOrWhiteSpace(input.TotalSchoolDays))
            values.Add(new("[TotalSchoolDays]", input.TotalSchoolDays.Trim()));
        var (qualCode, qualTitle) = QualificationText(student);
        values.Add(new("[QualificationCode]", qualCode));
        values.Add(new("[QualificationTitle]", qualTitle));
        return EmailPlaceholders.Apply(ReplaceQualificationWording(template, student), values);
    }

    /// <summary>The student's qualification code and title (UEE30820 when the course is blank).</summary>
    public static (string Code, string Title) QualificationText(StudentProfile student)
    {
        var code = Qualifications.NormalizeCode(student.Course);
        if (code.Length == 0) return (Qualifications.Uee30820Code, Qualifications.Uee30820Title);
        var title = (student.CourseTitle ?? "").Trim();
        if (title.Length == 0 && code.StartsWith(Qualifications.Uee30820Code, StringComparison.Ordinal))
            title = Qualifications.Uee30820Title;
        return (code, title);
    }

    /// <summary>
    /// test18: the built-in templates name "UEE30820 - Certificate III in Electrotechnology Electrician". For a student in
    /// another qualification that wording is swapped for the student's own course code and title. UEE30820 students
    /// (and students with no course code) get exactly the test17 text.
    /// </summary>
    public static string ReplaceQualificationWording(string? template, StudentProfile student)
    {
        var body = template ?? "";
        var code = Qualifications.NormalizeCode(student.Course);
        if (code.Length == 0 || code.StartsWith(Qualifications.Uee30820Code, StringComparison.Ordinal)) return body;
        if (!body.Contains(Qualifications.Uee30820TemplateText, StringComparison.Ordinal)) return body;
        var (qc, qt) = QualificationText(student);
        var replacement = string.IsNullOrWhiteSpace(qt) ? qc : qc + " - " + qt;
        return body.Replace(Qualifications.Uee30820TemplateText, replacement, StringComparison.Ordinal);
    }

    public static string AppendSignatureAndVersion(string body, byte[]? signatureImage, string versionText)
    {
        var html = body ?? "";
        if (signatureImage is { Length: > 0 })
        {
            var mime = "image/jpeg";
            html += "<br><img src='data:" + mime + ";base64," + Convert.ToBase64String(signatureImage) + "' width='90%'> " + (versionText ?? "");
        }
        else if (!string.IsNullOrWhiteSpace(versionText))
        {
            html += "<br>" + versionText;
        }
        return html;
    }
}

public static class EmailRouting
{
    public static (string To, string Cc, string Bcc) Recipients(
        string subject, StudentProfile student, EmailSettingsAddresses addresses, string? templateCc = null)
    {
        if (subject == "Student Investigation")
        {
            var cc = EmailAddressList.Merge(addresses.Admin, addresses.ApptrainCc, addresses.AdminCc, templateCc);
            return (addresses.Apptrain ?? "", cc, "");
        }

        var to = student.EmployerEmail ?? "";
        var ccNormal = EmailAddressList.Merge(student.PersonalEmail, addresses.AdminCc, templateCc);
        return (to, ccNormal, addresses.Admin ?? "");
    }
}

public static class EmailComposer
{
    public static ComposeResult Compose(
        StudentProfile student,
        NoticeInput input,
        string? templateBody,
        EmailSettingsAddresses addresses,
        byte[]? signatureImage,
        DateTime? lastStudentReportDate) =>
        Compose(student, input, templateBody, addresses,
            new EmailSignatureChoice
            {
                Mode = EmailSignatureMode.Image,
                ImageBytes = signatureImage,
                VersionText = input.VersionText ?? ""
            },
            lastStudentReportDate);

    public static ComposeResult Compose(
        StudentProfile student,
        NoticeInput input,
        string? templateBody,
        EmailSettingsAddresses addresses,
        EmailSignatureChoice signature,
        DateTime? lastStudentReportDate,
        string? templateCc = null,
        string? unitsRequiringImprovementHtml = null)
    {
        var subject = input.Subject?.Trim() ?? "";
        if (NoticeValidation.IsTermOrYearly(subject) && lastStudentReportDate is null)
        {
            return new ComposeResult
            {
                Succeeded = false,
                NeedsLastReportDate = true,
                Message = "It seems this student has never had a previous Student Report before. Please select the date when this log started."
            };
        }

        // v3.2 builds a missingFields string but never populates it, so Submit is not blocked.
        var validation = NoticeValidation.Validate(subject, input);

        var body = EmailTemplateEngine.Fill(templateBody ?? "", student, input, lastStudentReportDate);
        if (!string.IsNullOrWhiteSpace(unitsRequiringImprovementHtml))
        {
            if (body.Contains(ProfilingCorrespondence.UnitsToken, StringComparison.OrdinalIgnoreCase))
                body = body.Replace(ProfilingCorrespondence.UnitsToken, unitsRequiringImprovementHtml, StringComparison.OrdinalIgnoreCase);
            else if (!ProfilingCorrespondence.TryInsertBetweenSubmitAndEsv(body, unitsRequiringImprovementHtml, ProfilingCorrespondence.LooksLikeHtml(body), out body))
                body += (ProfilingCorrespondence.LooksLikeHtml(body) ? "<br><br>" : Environment.NewLine + Environment.NewLine) + unitsRequiringImprovementHtml;
        }
        if (subject == ProfilingCorrespondence.OutstandingAlertSubject && !string.IsNullOrWhiteSpace(input.ProfilingSummaryHtml))
            body += input.ProfilingSummaryHtml;

        var applied = EmailSignature.Apply(body, signature);
        body = applied.Html;
        var route = EmailRouting.Recipients(subject, student, addresses, templateCc);
        var draft = new MailDraft
        {
            To = route.To,
            Cc = route.Cc,
            Bcc = route.Bcc,
            Subject = subject,
            HtmlBody = body,
            PreserveOutlookDefaultSignature = applied.PreserveOutlookDefault
        };
        return new ComposeResult
        {
            Succeeded = true,
            Draft = draft,
            HtmlBody = body,
            Validation = validation,
            SideEffect = NoticeValidation.SideEffectFor(subject),
            Message = "Your Email has been Generated!"
        };
    }
}

public static class StudentLogsSideEffects
{
    public static async Task ApplyAsync(
        ISiteStore store,
        string studentId,
        NoticeSideEffect effect,
        CancellationToken cancellationToken = default)
    {
        if (effect == NoticeSideEffect.None) return;
        var sid = StudentId.Normalize(studentId);
        var items = await store.GetItemsAsync(SharePointSchema.StudentLogs, cancellationToken).ConfigureAwait(false);
        var current = items.FirstOrDefault(r => StudentId.Normalize(Get(r, "Student ID")) == sid);

        if (effect == NoticeSideEffect.TermOrYearlyReset)
        {
            if (current is not null && current.TryGetValue("ID", out var id) && id is not null)
            {
                await store.UpdateItemFieldsAsync(SharePointSchema.StudentLogs, id, new Dictionary<string, object?>
                {
                    ["Absent"] = 0,
                    ["Late Arrival"] = 0,
                    ["Early Departure"] = 0,
                    ["LastStudentReportDate"] = DateTime.Now
                }, cancellationToken).ConfigureAwait(false);
            }
            else
            {
                // v3.2 insert path only writes the three counters as 0, not Yearly_* and not LastStudentReportDate.
                await store.AddItemsAsync(SharePointSchema.StudentLogs, new[]
                {
                    new Dictionary<string, object?>
                    {
                        ["Title"] = sid,
                        ["Student ID"] = sid,
                        ["Absent"] = 0,
                        ["Late Arrival"] = 0,
                        ["Early Departure"] = 0
                    }
                }, cancellationToken).ConfigureAwait(false);
            }
            return;
        }

        var field = effect switch
        {
            NoticeSideEffect.Absent => ("Absent", "Yearly_Absent"),
            NoticeSideEffect.LateArrival => ("Late Arrival", "Yearly_Late_Arrival"),
            NoticeSideEffect.EarlyDeparture => ("Early Departure", "Yearly_Early_Departure"),
            _ => (null, null)
        };
        if (field.Item1 is null) return;

        if (current is not null && current.TryGetValue("ID", out var existingId) && existingId is not null)
        {
            var next = ToInt(current, field.Item1) + 1;
            var yearly = ToInt(current, field.Item2!) + 1;
            await store.UpdateItemFieldsAsync(SharePointSchema.StudentLogs, existingId, new Dictionary<string, object?>
            {
                [field.Item1] = next,
                [field.Item2!] = yearly
            }, cancellationToken).ConfigureAwait(false);
        }
        else
        {
            await store.AddItemsAsync(SharePointSchema.StudentLogs, new[]
            {
                new Dictionary<string, object?>
                {
                    ["Title"] = sid,
                    ["Student ID"] = sid,
                    [field.Item1] = 1,
                    [field.Item2!] = 1
                }
            }, cancellationToken).ConfigureAwait(false);
        }
    }

    public static async Task WriteInvestigationFieldsAsync(
        ISiteStore store,
        string studentId,
        string emailed,
        string rang,
        string other,
        string otherText,
        CancellationToken cancellationToken = default)
    {
        var sid = StudentId.Normalize(studentId);
        var items = await store.GetItemsAsync(SharePointSchema.StudentLogs, cancellationToken).ConfigureAwait(false);
        var current = items.FirstOrDefault(r => StudentId.Normalize(Get(r, "Student ID")) == sid);
        var fields = new Dictionary<string, object?>
        {
            ["Apptrain-Studentbeenemailed"] = emailed,
            ["AppTrain-Haveyourangstudents"] = rang,
            ["AppTrain-OtherFormofcontact"] = other,
            ["AppTrain-OtherText"] = otherText
        };
        if (current is not null && current.TryGetValue("ID", out var id) && id is not null)
        {
            await store.UpdateItemFieldsAsync(SharePointSchema.StudentLogs, id, fields, cancellationToken).ConfigureAwait(false);
            return;
        }

        fields["Title"] = sid;
        fields["Student ID"] = sid;
        await store.AddItemsAsync(SharePointSchema.StudentLogs, new[] { fields }, cancellationToken).ConfigureAwait(false);
    }

    public static async Task SetLastReportDateAsync(
        ISiteStore store,
        string studentId,
        DateTime date,
        CancellationToken cancellationToken = default)
    {
        var sid = StudentId.Normalize(studentId);
        var items = await store.GetItemsAsync(SharePointSchema.StudentLogs, cancellationToken).ConfigureAwait(false);
        var current = items.FirstOrDefault(r => StudentId.Normalize(Get(r, "Student ID")) == sid);
        if (current is not null && current.TryGetValue("ID", out var id) && id is not null)
        {
            await store.UpdateItemFieldsAsync(
                SharePointSchema.StudentLogs, id,
                new Dictionary<string, object?> { ["LastStudentReportDate"] = date },
                cancellationToken).ConfigureAwait(false);
        }
        // v3.2 LastReportDatePicker only UPDATEs; it does not insert a StudentLogs row.
    }

    /// <summary>v3.2 ResetApptrainData: LastStudentReportDate older than 14 days (not NULL) clears that date and the AppTrain fields.</summary>
    public static async Task<int> ResetApptrainDataAsync(ISiteStore store, CancellationToken cancellationToken = default)
    {
        var cutoff = DateTime.Now.AddDays(-14);
        var items = await store.GetItemsAsync(SharePointSchema.StudentLogs, cancellationToken).ConfigureAwait(false);
        var updates = new List<(object Id, IReadOnlyDictionary<string, object?> Fields)>();
        foreach (var row in items)
        {
            if (!TryDate(row, "LastStudentReportDate", out var date) || date >= cutoff) continue;
            if (!row.TryGetValue("ID", out var id) || id is null) continue;
            updates.Add((id, new Dictionary<string, object?>
            {
                ["LastStudentReportDate"] = null,
                ["Apptrain-Studentbeenemailed"] = null,
                ["AppTrain-Haveyourangstudents"] = null,
                ["Apptrain-OtherFormofcontact"] = null,
                ["AppTrain-OtherText"] = ""
            }));
        }
        if (updates.Count > 0)
            await store.UpdateItemsAsync(SharePointSchema.StudentLogs, updates, cancellationToken).ConfigureAwait(false);
        return updates.Count;
    }

    private static string Get(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) && value is not null ? value.ToString() ?? "" : "";

    private static int ToInt(IReadOnlyDictionary<string, object?> row, string key)
    {
        if (!row.TryGetValue(key, out var value) || value is null) return 0;
        if (value is int i) return i;
        if (value is long l) return (int)l;
        if (value is double d) return (int)d;
        int.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture), out var n);
        return n;
    }

    private static bool TryDate(IReadOnlyDictionary<string, object?> row, string key, out DateTime date)
    {
        date = default;
        if (!row.TryGetValue(key, out var value) || value is null) return false;
        if (value is DateTime dt) { date = dt; return true; }
        return AustralianDate.TryParse(value, out date);
    }
}

public static class EmailDirectory
{
    public static async Task<EmailSettingsAddresses> LoadAddressesAsync(ISiteStore store, CancellationToken cancellationToken = default)
    {
        var items = await store.GetItemsAsync(SharePointSchema.EmailSettings, cancellationToken).ConfigureAwait(false);
        IReadOnlyDictionary<string, object?>? Row(string sendTo) =>
            items.FirstOrDefault(r => string.Equals(Text(r, "SendTo"), sendTo, StringComparison.OrdinalIgnoreCase));
        string Find(string sendTo) => Row(sendTo) is { } row ? Text(row, "EmailAddress") : "";
        string FindCc(string sendTo) => Row(sendTo) is { } row ? EmailAddressList.Normalize(Text(row, "EmailCc")) : "";
        return new EmailSettingsAddresses
        {
            Admin = Find("Admin"),
            Apptrain = Find("Apptrain"),
            Trades = Find("Trades"),
            AdminCc = FindCc("Admin"),
            ApptrainCc = FindCc("Apptrain"),
            TradesCc = FindCc("Trades")
        };
    }

    /// <summary>13 Dec 2026 (fix 4): saves one route (Admin, Apptrain or Trades) with its Cc to the same email settings rows Settings, Student reporting, Email
    /// Settings uses (SAR_SendTo). Settings, Email, Email routing addresses calls this too, so both places always show and save the same rows.</summary>
    public static async Task SaveRouteAsync(ISiteStore store, string sendTo, string address, string cc, CancellationToken cancellationToken = default)
    {
        var items = await store.GetItemsAsync(SharePointSchema.EmailSettings, cancellationToken).ConfigureAwait(false);
        var row = items.FirstOrDefault(r => string.Equals(Text(r, "SendTo"), sendTo, StringComparison.OrdinalIgnoreCase));
        var fields = new Dictionary<string, object?>
        {
            ["Title"] = sendTo,
            ["SendTo"] = sendTo,
            ["EmailAddress"] = (address ?? "").Trim(),
            ["EmailCc"] = EmailAddressList.Normalize(cc)
        };
        try
        {
            if (row is not null && row.TryGetValue("ID", out var id) && id is not null)
                await store.UpdateItemFieldsAsync(SharePointSchema.EmailSettings, id, fields, cancellationToken).ConfigureAwait(false);
            else
                await store.AddItemsAsync(SharePointSchema.EmailSettings, new[] { fields }, cancellationToken).ConfigureAwait(false);
        }
        catch
        {
            fields.Remove("EmailCc");
            if (row is not null && row.TryGetValue("ID", out var id) && id is not null)
                await store.UpdateItemFieldsAsync(SharePointSchema.EmailSettings, id, fields, cancellationToken).ConfigureAwait(false);
            else
                await store.AddItemsAsync(SharePointSchema.EmailSettings, new[] { fields }, cancellationToken).ConfigureAwait(false);
        }
    }

    /// <summary>Saves the three routes. The addresses are checked first: a Cc must be valid addresses separated by semicolons. Returns null when saved, else the problem.</summary>
    public static async Task<string?> SaveAddressesAsync(ISiteStore store, EmailSettingsAddresses a, CancellationToken cancellationToken = default)
    {
        if (!EmailAddressList.TryValidate(a.AdminCc, out var error) || !EmailAddressList.TryValidate(a.ApptrainCc, out error) || !EmailAddressList.TryValidate(a.TradesCc, out error)) return error;
        await SaveRouteAsync(store, "Admin", a.Admin, a.AdminCc, cancellationToken).ConfigureAwait(false);
        await SaveRouteAsync(store, "Apptrain", a.Apptrain, a.ApptrainCc, cancellationToken).ConfigureAwait(false);
        await SaveRouteAsync(store, "Trades", a.Trades, a.TradesCc, cancellationToken).ConfigureAwait(false);
        return null;
    }

    public static async Task<string?> LoadTemplateBodyAsync(ISiteStore store, string subject, CancellationToken cancellationToken = default)
    {
        var items = await store.GetItemsAsync(SharePointSchema.EmailTemplates, cancellationToken).ConfigureAwait(false);
        var row = items.FirstOrDefault(r => string.Equals(Text(r, "EmailSubject"), subject, StringComparison.OrdinalIgnoreCase));
        return row is null ? null : Text(row, "EmailBody");
    }

    public static async Task<string?> LoadTemplateHelpAsync(ISiteStore store, string subject, CancellationToken cancellationToken = default)
    {
        var items = await store.GetItemsAsync(SharePointSchema.EmailTemplates, cancellationToken).ConfigureAwait(false);
        var row = items.FirstOrDefault(r => string.Equals(Text(r, "EmailSubject"), subject, StringComparison.OrdinalIgnoreCase));
        return row is null ? null : Text(row, "EmailHelp");
    }

    public static async Task<string> LoadTemplateCcAsync(ISiteStore store, string subject, CancellationToken cancellationToken = default)
    {
        var items = await store.GetItemsAsync(SharePointSchema.EmailTemplates, cancellationToken).ConfigureAwait(false);
        var row = items.FirstOrDefault(r =>
            !LeaEmailTemplates.IsAuthorityEmailsItem(Text(r, "Title"), Text(r, "EmailSubject")) &&
            string.Equals(Text(r, "EmailSubject"), subject, StringComparison.OrdinalIgnoreCase));
        return row is null ? "" : EmailAddressList.Normalize(Text(row, "EmailCc"));
    }

    public static async Task<IReadOnlyList<string>> LoadSubjectsAsync(ISiteStore store, CancellationToken cancellationToken = default)
    {
        var items = await store.GetItemsAsync(SharePointSchema.EmailTemplates, cancellationToken).ConfigureAwait(false);
        var fromStore = items
            .Where(r => !LeaEmailTemplates.IsAuthorityEmailsItem(Text(r, "Title"), Text(r, "EmailSubject")))
            .Select(r => Text(r, "EmailSubject"))
            .Where(s => s.Length > 0 && !LeaEmailTemplates.IsAuthoritySubject(s))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();
        // Guarantee the 17 v3.2 general subjects are offered even if a body has not been pasted yet.
        // Authority to Sit emails are not general templates and are not included here.
        foreach (var subject in SharePointSchema.DefaultEmailSubjects)
        {
            if (LeaEmailTemplates.IsAuthoritySubject(subject)) continue;
            if (!fromStore.Any(s => s.Equals(subject, StringComparison.OrdinalIgnoreCase)))
                fromStore.Add(subject);
        }
        fromStore.Sort(StringComparer.OrdinalIgnoreCase);
        return fromStore;
    }

    public static async Task<IReadOnlyList<(string Name, string Email)>> LoadCertIiiTeachersAsync(ISiteStore store, CancellationToken cancellationToken = default)
    {
        var items = await store.GetItemsAsync(SharePointSchema.TeacherList, cancellationToken).ConfigureAwait(false);
        return items
            .Where(r => string.Equals(Text(r, "Highest_Certificate_Taught"), "Certificate III", StringComparison.OrdinalIgnoreCase))
            .Select(r => (HubTeachers.NameOf(r), Text(r, "Email")))
            .Where(t => t.Item1.Length > 0)
            .OrderBy(t => t.Item1, StringComparer.OrdinalIgnoreCase)
            .ToArray();
    }

    public static async Task<byte[]?> LoadSignatureAsync(ISiteStore store, CancellationToken cancellationToken = default)
    {
        try
        {
            var file = await store.TryReadLibraryFileAsync(
                SharePointSchema.AssetsLibrary,
                SharePointSchema.SignatureFilePrefix,
                cancellationToken).ConfigureAwait(false);
            return file?.Content is { Length: > 0 } ? file.Content : null;
        }
        catch
        {
            return null;
        }
    }

    private static string Text(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) && value is not null ? value.ToString()?.Trim() ?? "" : "";
}
