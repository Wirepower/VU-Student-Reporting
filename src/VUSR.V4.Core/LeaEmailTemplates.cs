using System.Globalization;
using System.Net;

namespace VUSR.SharePoint.Core;

public enum LeaEmailKind
{
    SwpLet,
    Lep,
    Outstanding
}

public sealed class LeaEmailTemplate
{
    public required LeaEmailKind Kind { get; init; }
    public required string Subject { get; init; }
    public required string HtmlBody { get; init; }
    public string Cc { get; init; } = "";
}

public sealed class LeaEmailValues
{
    public string GivenName { get; init; } = "";
    public string FamilyName { get; init; } = "";
    public string StudentId { get; init; } = "";
    public string TeacherName { get; init; } = "";
    public string Assessment { get; init; } = "";
    public string Outstanding { get; init; } = "";
    public DateTime Date { get; init; } = DateTime.Today;
    /// <summary>1.1.1: booking placeholders from the Authority to Sit Bookings application ({BookingStudentId} and so on). Empty outside it.</summary>
    public IReadOnlyDictionary<string, string>? Extra { get; init; }
}

/// <summary>
/// 3.0.0 L (Frank, 19 Nov 2026): built-in defaults for SWP/LET, LEP and Outstanding (verbatim from ats-email-default-templates.md).
/// The V3.2 single congratulations email (DefaultSubject, DefaultBodyHtml) and the old Outstanding wording are kept only so saved
/// templates can be recognised and repaired. LEP is chosen whenever the LEP tick is on, even if SWP/LET is also ticked.
/// An organisation can save its own default per template (Set as default). Restore default uses it, Restore original uses these.
/// </summary>
public static class LeaEmailTemplates
{
    public const string SwpLetTitle = "Authority to Sit - SWP/LET";
    public const string LepTitle = "Authority to Sit - LEP";
    public const string OutstandingTitle = "Authority to Sit - Outstanding";
    /// <summary>3.0.0 L: the organisation's own default for a template is a row with this suffix on the title (same list, no schema change).</summary>
    public const string SavedDefaultSuffix = " (organisation default)";
    /// <summary>3.0.0 L: marks the one-time template repair as done.</summary>
    public const string RepairDoneTitle = "Authority to Sit - template repair 3.0.0";

    /// <summary>V3.2 subject and body (one congratulations email for both). Old saved templates only.</summary>
    public const string DefaultSubject = "Congratulations - LEA Authorisation Form";

    public const string DefaultBodyHtml =
        "Hi [studentFirstname] [studentSurname],<br><br>" +
        "Congratulations. Please find attached your completed LEA Authorisation Form.<br><br>" +
        "Kind regards,<br>" +
        "Electrotechnology Administration";

    public const string SwpLetSubject = "Congratulations - SWP/LET LEA Authorisation Form";
    public const string LepSubject = "Congratulations - SWP/LET/LEP LEA Authorisation Form";

    const string SwpItem = "<li>SWP (Safe Working Practice): 50 minutes, including reading time. This assessment covers the safe isolation, disconnection and reconnection of electrical equipment and wiring.</li>";
    const string LetItem = "<li>LET (Licensed Electrician\u2019s Theory): 2 hours and 15 minutes, including reading time. This written assessment covers Australian Standards, regulations and Certificate III in Electrotechnology theory.</li>";
    const string LepItem = "<li>LEP (Licensed Electrician\u2019s Practical): 4 hours, including reading time. This practical assessment covers meter panel and switchboard design and connection, MEN system testing, visual defect identification and installation testing.</li>";

    static string Congratulations(string form, string items) =>
        "<p>Hi [studentFirstname] [studentSurname],</p>" +
        "<p>Congratulations.</p>" +
        "<p>Please find attached your completed " + form + " LEA Authorisation Form. This confirms that you are authorised to proceed with the following LEA assessments:</p>" +
        "<ul>" + items + "</ul>" +
        "<p>Please retain this form and present it when required for your assessments.</p>" +
        "<p>Kind regards,</p>" +
        "<p>Electrotechnology Administration</p>";

    public static readonly string SwpLetBodyHtml = Congratulations("SWP/LET", SwpItem + LetItem);
    public static readonly string LepBodyHtml = Congratulations("SWP/LET/LEP", SwpItem + LetItem + LepItem);

    public static readonly IReadOnlyList<EmailPlaceholder> OutstandingPlaceholders =
    [
        new EmailPlaceholder("[studentFirstname]", "Student's given name"),
        new EmailPlaceholder("[studentSurname]", "Student's family name"),
        new EmailPlaceholder("[assessment]", "The assessment applied for (SWP/LET or LEP)"),
        new EmailPlaceholder("[outstanding]", "What is still outstanding (missing units by code and name, profiling, DV minimums)"),
        new EmailPlaceholder("[studentID]", "Student ID"),
        new EmailPlaceholder("[Todaydate]", "Today's date"),
        new EmailPlaceholder("{StudentName}", "Student's full name (older templates)"),
        new EmailPlaceholder("{Assessment}", "The assessment applied for (older templates)"),
        new EmailPlaceholder("{Outstanding}", "What is still outstanding (older templates)"),
    ];

    public static readonly IReadOnlyList<string> PlaceholderHelp =
        EmailPlaceholders.Authority.Select(p => p.Token).ToList();

    /// <summary>The pre-3.0.0 Outstanding default. It wrongly sent students to the staff-only Student units window. Repair only.</summary>
    public const string OldOutstandingSubject = "{Assessment} application — what's still outstanding";

    public const string OldOutstandingBodyHtml =
        "Hi {StudentName},<br><br>" +
        "Thank you for your {Assessment} Authority to Sit application. The following is still outstanding:<br><br>" +
        "{Outstanding}<br><br>" +
        "Please arrange these through the Student units window. When everything is ready we can approve your application and send the authorisation form.<br><br>" +
        "Kind regards,<br>" +
        "Electrotechnology Administration";

    /// <summary>3.0.0 L: Outstanding default, FINAL v2 (Frank, 19 Nov 2026 8:34am).</summary>
    public const string OutstandingSubject = "[assessment] application - items still outstanding";

    public const string OutstandingBodyHtml =
        "<p>Hi [studentFirstname] [studentSurname],</p>" +
        "<p>Thank you for submitting your [assessment] Authority to Sit application.</p>" +
        "<p>The following items are still outstanding:</p>" +
        "<p>[outstanding]</p>" +
        "<p>Please complete the outstanding items and let us know once they have been completed.</p>" +
        "<p>Once these items have been completed, please rebook your Authority to Sit Request.</p>" +
        "<p>Kind regards,</p>" +
        "<p>Electrotechnology Administration</p>";

    /// <summary>The built-in (original) default for a template.</summary>
    public static LeaEmailTemplate Default(LeaEmailKind kind) => kind switch
    {
        LeaEmailKind.Outstanding => new() { Kind = kind, Subject = OutstandingSubject, HtmlBody = OutstandingBodyHtml, Cc = "" },
        LeaEmailKind.Lep => new() { Kind = kind, Subject = LepSubject, HtmlBody = LepBodyHtml, Cc = "" },
        _ => new() { Kind = kind, Subject = SwpLetSubject, HtmlBody = SwpLetBodyHtml, Cc = "" },
    };

    public static bool IsAuthorityTitle(string? title) =>
        Same(title, SwpLetTitle) || Same(title, LepTitle) || Same(title, OutstandingTitle) || Same(title, DefaultSubject) || Same(title, RepairDoneTitle)
        || Same(title, SwpLetTitle + SavedDefaultSuffix) || Same(title, LepTitle + SavedDefaultSuffix) || Same(title, OutstandingTitle + SavedDefaultSuffix);

    /// <summary>The old and new Authority to Sit subjects (3.0.0 L keeps recognising the V3.2 one).</summary>
    public static bool IsAuthoritySubject(string? subject) =>
        Same(subject, DefaultSubject) || Same(subject, SwpLetTitle) || Same(subject, LepTitle) || Same(subject, SwpLetSubject) || Same(subject, LepSubject)
        || Same(subject, "SWP/LET LEA Authorisation Form") || Same(subject, "SWP/LET/LEP LEA Authorisation Form");

    /// <summary>
    /// True for Authority to Sit rows (keyed by Title) and for the old general
    /// 'Congratulations - LEA Authorisation Form' subject. Those belong only on the
    /// Authority Emails tab and must not appear in the general Email Templates editor.
    /// </summary>
    public static bool IsAuthorityEmailsItem(string? title, string? subject) =>
        IsAuthorityTitle(title) || IsAuthoritySubject(subject) || ProfilingCorrespondence.IsReservedTitle(title);

    private static bool Same(string? a, string b) =>
        string.Equals((a ?? "").Trim(), b, StringComparison.OrdinalIgnoreCase);

    public static LeaEmailKind Choose(bool safeAssessment, bool licensedAssessment) =>
        licensedAssessment ? LeaEmailKind.Lep : LeaEmailKind.SwpLet;

    public static string TitleOf(LeaEmailKind kind) => kind switch
    {
        LeaEmailKind.Lep => LepTitle,
        LeaEmailKind.Outstanding => OutstandingTitle,
        _ => SwpLetTitle
    };

    public static string AssessmentLabel(bool safeAssessment, bool licensedAssessment)
    {
        if (licensedAssessment && safeAssessment)
            return "Licenced Electrician's Practical (LEP) Assessment";
        if (licensedAssessment)
            return "Licenced Electrician's Practical (LEP) Assessment";
        return "Safe Working Practice (SWP) and Licenced Electrician's Theory (LET) Assessment";
    }

    public static string Apply(string template, LeaEmailValues values)
    {
        var text = template ?? "";
        var given = values.GivenName ?? "";
        var family = values.FamilyName ?? "";
        var full = (given + " " + family).Trim();
        var today = values.Date.ToString("dd/MM/yyyy", CultureInfo.GetCultureInfo("en-AU"));
        return EmailPlaceholders.Apply(text, new[]
        {
            new KeyValuePair<string, string?>("[studentFirstname]", given),
            new KeyValuePair<string, string?>("[studentSurname]", family),
            new KeyValuePair<string, string?>("[studentName]", full),
            new KeyValuePair<string, string?>("{StudentName}", full),
            new KeyValuePair<string, string?>("[studentID]", values.StudentId ?? ""),
            new KeyValuePair<string, string?>("[TeacherName]", values.TeacherName ?? ""),
            new KeyValuePair<string, string?>("[Assessment]", values.Assessment ?? ""),
            new KeyValuePair<string, string?>("{Assessment}", values.Assessment ?? ""),
            new KeyValuePair<string, string?>("[assessment]", values.Assessment ?? ""),
            new KeyValuePair<string, string?>("[outstanding]", values.Outstanding ?? ""),
            new KeyValuePair<string, string?>("[Outstanding]", values.Outstanding ?? ""),
            new KeyValuePair<string, string?>("{Outstanding}", values.Outstanding ?? ""),
            new KeyValuePair<string, string?>("[Todaydate]", today)
        }.Concat((values.Extra ?? new Dictionary<string, string>()).Select(kv => new KeyValuePair<string, string?>(kv.Key, kv.Value))));
    }

    /// <summary>V3.2 stored the body as plain text and HTML-encoded it when opening Outlook.</summary>
    public static string V32CongratulationsPlainText(string studentName)
    {
        return "Hi " + studentName + "," + Environment.NewLine + Environment.NewLine +
               "Congratulations. Please find attached your completed LEA Authorisation Form." + Environment.NewLine + Environment.NewLine +
               "Kind regards," + Environment.NewLine +
               "Electrotechnology Administration";
    }

    public static string V32CongratulationsHtml(string studentName)
    {
        var body = V32CongratulationsPlainText(studentName);
        return WebUtility.HtmlEncode(body).Replace("\r\n", "<br>").Replace("\n", "<br>");
    }
}
