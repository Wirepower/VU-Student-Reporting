namespace VUSR.SharePoint.Core;

public sealed record EmailPlaceholder(string Token, string Description, bool IsHtmlTip = false);

/// <summary>Placeholder catalog, HTML tips, and longest-first replacement so prefixes cannot collide.</summary>
public static class EmailPlaceholders
{
    public static readonly IReadOnlyList<EmailPlaceholder> Notice = new[]
    {
        new EmailPlaceholder("[studentFirstname]", "Student's given name"),
        new EmailPlaceholder("[studentSurname]", "Student's family name"),
        new EmailPlaceholder("[studentID]", "Student ID"),
        new EmailPlaceholder("[employerFirstname]", "Employer's given name"),
        new EmailPlaceholder("[employerSurname]", "Employer's family name"),
        new EmailPlaceholder("[employerBusinessName]", "Employer or business name"),
        new EmailPlaceholder("[TeacherName]", "Reporting teacher's name"),
        new EmailPlaceholder("[TeacherEmail]", "Reporting teacher's email"),
        new EmailPlaceholder("[Todaydate]", "Today's date"),
        new EmailPlaceholder("[LastStudentReportDate]", "Date of the last student report"),
        new EmailPlaceholder("[ReportingDate]", "Date entered on Teacher Home"),
        new EmailPlaceholder("[ReportingTime]", "Time entered on Teacher Home"),
        new EmailPlaceholder("[AttPun]", "Attendance and punctuality rating"),
        new EmailPlaceholder("[ClassRoomEngagement]", "Classroom engagement rating"),
        new EmailPlaceholder("[CourseProg]", "Course progression rating"),
        new EmailPlaceholder("[AbsentLog]", "Absent count for this period"),
        new EmailPlaceholder("[LateLog]", "Late arrival count for this period"),
        new EmailPlaceholder("[EarlyLog]", "Early departure count for this period"),
        new EmailPlaceholder("[YearlyAbsentLog]", "Yearly absent count"),
        new EmailPlaceholder("[YearlyLateLog]", "Yearly late arrival count"),
        new EmailPlaceholder("[YearlyEarlyLog]", "Yearly early departure count"),
        new EmailPlaceholder("[UnitCode]", "Selected unit code"),
        new EmailPlaceholder("[UnitTitle]", "Selected unit title"),
        new EmailPlaceholder("[Notes]", "Notes entered on Teacher Home"),
        new EmailPlaceholder("[EmailedStudent]", "Whether the student was emailed (investigation)"),
        new EmailPlaceholder("[RangStudent]", "Whether the student was phoned (investigation)"),
        new EmailPlaceholder("[OtherContactText]", "Details of the other form of contact"),
        new EmailPlaceholder("[OtherContact]", "Whether another form of contact was used"),
        new EmailPlaceholder("[TotalSchoolDays]", "Total school days (Yearly Student Report)"),
        new EmailPlaceholder("[QualificationCode]", "Student's qualification code (for example UEE30820)"),
        new EmailPlaceholder("[QualificationTitle]", "Student's qualification title")
    };

    public static readonly IReadOnlyList<EmailPlaceholder> Authority = new[]
    {
        new EmailPlaceholder("[studentFirstname]", "Student's given name"),
        new EmailPlaceholder("[studentSurname]", "Student's family name"),
        new EmailPlaceholder("[studentName]", "Student's full name"),
        new EmailPlaceholder("[studentID]", "Student ID"),
        new EmailPlaceholder("[TeacherName]", "Authorising teacher's name"),
        new EmailPlaceholder("[Assessment]", "The assessment this letter covers (SWP/LET or LEP)"),
        new EmailPlaceholder("[Todaydate]", "Today's date")
    };

    /// <summary>1.1.1: the Authority to Sit booking placeholders ({BookingStudentId} and so on) set by the timetable app from Settings,
    /// Microsoft Bookings. Empty unless the Authority to Sit Bookings page has placeholders. Shown in the Insert placeholder list.</summary>
    public static IReadOnlyList<EmailPlaceholder> AuthorityBooking { get; set; } = Array.Empty<EmailPlaceholder>();
    public static IReadOnlyList<EmailPlaceholder> AuthorityWithBooking => Authority.Concat(AuthorityBooking).ToList();

    public static readonly IReadOnlyList<EmailPlaceholder> HtmlTips = new[]
    {
        new EmailPlaceholder("<br>", "Line break (Enter also starts a new line)", true),
        new EmailPlaceholder("<b></b>", "Bold text", true),
        new EmailPlaceholder("<i></i>", "Italic text", true),
        new EmailPlaceholder("<u></u>", "Underlined text", true),
        new EmailPlaceholder("<p></p>", "Paragraph", true),
        new EmailPlaceholder("<a href=\"https://\"></a>", "Link (paste the address inside the quotes)", true)
    };

    /// <summary>
    /// Replace placeholders, longest token first, so a short token such as
    /// [OtherContact] cannot corrupt a longer one such as [OtherContactText].
    /// V3.2 replaced [OtherContact] first and left [OtherContactText] unfilled.
    /// </summary>
    public static string Apply(string? template, IEnumerable<KeyValuePair<string, string?>> values)
    {
        var body = template ?? "";
        foreach (var pair in values
                     .Where(v => !string.IsNullOrEmpty(v.Key))
                     .OrderByDescending(v => v.Key.Length)
                     .ThenBy(v => v.Key, StringComparer.Ordinal))
        {
            body = body.Replace(pair.Key, pair.Value ?? "");
        }
        return body;
    }

    public static IReadOnlyList<(string Shorter, string Longer)> PrefixCollisions(IEnumerable<string> tokens)
    {
        var list = tokens.Distinct(StringComparer.Ordinal).ToList();
        var pairs = new List<(string, string)>();
        for (var i = 0; i < list.Count; i++)
        {
            for (var j = 0; j < list.Count; j++)
            {
                if (i == j) continue;
                if (list[j].Length > list[i].Length && list[j].Contains(list[i], StringComparison.Ordinal))
                    pairs.Add((list[i], list[j]));
            }
        }
        return pairs;
    }
}
