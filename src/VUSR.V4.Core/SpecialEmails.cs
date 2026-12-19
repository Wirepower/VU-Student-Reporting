using System.Globalization;
using System.Net;
using System.Text;

namespace VUSR.SharePoint.Core;

public enum ReallocationTemplate
{
    NotYetCompetent = 0,
    MissedClassGroupMovedOn = 1,
    PracticalComponentIncomplete = 2,
    Other = 3
}

/// <summary>Outlook drafts and URLs for Stage 5 actions, matching v3.2 wording and routing.</summary>
public static class SpecialEmails
{
    // 7.0.0: the standalone's issue report form and bug report email are removed. Electrotechnology Hub's Report bugs is the one bug report.

    public const string ReallocationFormUrl =
        "https://forms.office.com/Pages/ResponsePage.aspx?id=Q6Mb1ViSpk6ZB0JtjITsErOyfUeCKqpCob_102aaYL5UMlNIRUs3UFZQSDRaUEZIUTJEMzcxNElFMS4u";

    public const string UnemploymentSixMonthWarning =
        "No further classes or unit progression until the student is employed.";

    public const string IncorrectDetailsUncheckPrompt =
        "Please check AgreementDashboard on StudentOne to confirm the correct employer details have been entered." +
        "\r\n\r\nYes — employer details are correct; uncheck this flag." +
        "\r\nNo — keep this flag checked until details are fixed.";

    public const string UnemployedUncheckPrompt =
        "Confirm student employer details are correct on StudentOne AgreementsDashboard before clearing this flag." +
        "\r\n\r\nYes — employer details are correct; uncheck this flag." +
        "\r\nNo — keep this flag checked (student still not employed).";

    public const string AppTrainNotifiedPrompt =
        "Has App-Train been notified?" +
        "\r\n\r\nYes — continue without creating an App-Train email." +
        "\r\nNo — continue and open an App-Train notification email draft.";

    public const string EmploymentStatusUnemployed = "Unemployed";
    public const string EmploymentStatusIncorrectDetails = "incorrectDetails";

    public static readonly string[] ReallocationTemplateLabels =
    {
        "Not yet competent (re-allocation)",
        "Missed class (group moved on)",
        "Practical component incomplete",
        "Other reason"
    };

    public static MailDraft IncorrectEmploymentDraft(
        StudentProfile student,
        EmailSettingsAddresses addresses,
        string submittedBy,
        string versionText,
        byte[]? signature,
        EmailSignatureChoice? choice = null)
    {
        var body =
            "Dear Administrator,<br><br>" +
            "I hope this message finds you well. I wanted to bring to your attention an issue regarding the employer details of a student.<br><br>" +
            "Student ID: " + WebUtility.HtmlEncode(student.StudentId) + "<br>" +
            "Student Name: " + WebUtility.HtmlEncode((student.GivenName + " " + student.FamilyName).Trim()) + "<br>" +
            "Student Email: " + WebUtility.HtmlEncode(student.PersonalEmail) + "<br>" +
            "Student Contact Phone Number: " + WebUtility.HtmlEncode(student.Mobile) + "<br><br>" +
            "It has come to our notice that there may be discrepancies in the employer information of the above-mentioned student.<br>" +
            "As part of our commitment to accuracy and compliance, it's crucial for us to ensure that all student records are up-to-date.<br><br>" +
            "If the student is currently employed, we kindly request your assistance in verifying and updating their employer details in the Student ONE database.<br>" +
            "If, however, the student is not currently employed, we kindly request the removal of any outdated employer information from their Student ONE profile.<br><br>" +
            "Your attention to this matter would be greatly appreciated.<br><br>" +
            "Thank you for your cooperation.<br><br>" +
            "Submitted by: " + WebUtility.HtmlEncode(submittedBy) + "<br><br>" +
            "This message is auto-generated for your convenience.";
        var applied = EmailSignature.Apply(body, choice ?? ImageChoice(signature, versionText));
        return new MailDraft
        {
            To = addresses.Trades ?? "",
            Cc = EmailAddressList.Normalize(addresses.TradesCc),
            Subject = "Student Amendment Request - Incorrect Employer Information",
            HtmlBody = applied.Html,
            PreserveOutlookDefaultSignature = applied.PreserveOutlookDefault
        };
    }

    public static MailDraft AmendExemplarEmailDraft(
        StudentProfile student,
        string newEmail,
        EmailSettingsAddresses addresses,
        string versionText,
        byte[]? signature,
        EmailSignatureChoice? choice = null)
    {
        var name = (student.GivenName + " " + student.FamilyName).Trim();
        var body =
            "Hello Trades,<br><br>" +
            "The Exemplar profiling email for the following student has been amended or assigned.<br><br>" +
            "Student ID: " + WebUtility.HtmlEncode(student.StudentId) + "<br>" +
            "Student Name: " + WebUtility.HtmlEncode(name) + "<br>" +
            "Profiling email: " + WebUtility.HtmlEncode(newEmail) + "<br>";
        var applied = EmailSignature.Apply(body, choice ?? ImageChoice(signature, versionText));
        return new MailDraft
        {
            To = addresses.Trades ?? "",
            Cc = EmailAddressList.Normalize(addresses.TradesCc),
            Subject = "Student Amendment Request - Amend/Assign Exemplar profiling email",
            HtmlBody = applied.Html,
            PreserveOutlookDefaultSignature = applied.PreserveOutlookDefault
        };
    }

    public static MailDraft UnemploymentNotificationDraft(
        StudentProfile student,
        DateTime unemploymentDate,
        EmailSettingsAddresses addresses,
        string versionText,
        byte[]? signature,
        EmailSignatureChoice? choice = null)
    {
        var au = CultureInfo.GetCultureInfo("en-AU");
        string Detail(string value) => string.IsNullOrWhiteSpace(value) ? "Not available" : value;
        var body = new StringBuilder()
            .Append("Hello App-Train,<br><br>")
            .Append("Please be advised that the following student has declared they are no longer employed.<br><br>")
            .Append("Date student declared no longer employed: ").Append(unemploymentDate.ToString("dd/MM/yyyy", au)).Append("<br><br>")
            .Append("Student details:<br>")
            .Append("Student ID: ").Append(WebUtility.HtmlEncode(Detail(student.StudentId))).Append("<br>")
            .Append("First name: ").Append(WebUtility.HtmlEncode(Detail(student.GivenName))).Append("<br>")
            .Append("Surname: ").Append(WebUtility.HtmlEncode(Detail(student.FamilyName))).Append("<br>")
            .Append("Personal email: ").Append(WebUtility.HtmlEncode(Detail(student.PersonalEmail))).Append("<br>")
            .Append("Mobile: ").Append(WebUtility.HtmlEncode(Detail(student.Mobile))).Append("<br>")
            .Append("Block group: ").Append(WebUtility.HtmlEncode(Detail(student.BlockGroupCode))).Append("<br>")
            .Append("Apprenticeship Client ID: ").Append(WebUtility.HtmlEncode(Detail(student.ApprenticeshipClientId))).Append("<br>")
            .Append("Address: ").Append(WebUtility.HtmlEncode(Detail(student.Address))).Append("<br><br>")
            .Append("Employer details:<br>")
            .Append("Employer given name: ").Append(WebUtility.HtmlEncode(Detail(student.EmployerGivenName))).Append("<br>")
            .Append("Employer surname: ").Append(WebUtility.HtmlEncode(Detail(student.EmployerSurname))).Append("<br>")
            .Append("Employer / business name: ").Append(WebUtility.HtmlEncode(Detail(student.EmployerName))).Append("<br>")
            .Append("Employer email: ").Append(WebUtility.HtmlEncode(Detail(student.EmployerEmail))).Append("<br>");
        var subject =
            Detail(student.StudentId) + " - " +
            (student.GivenName + " " + student.FamilyName).Trim() +
            " - Declared no longer employed as of " + unemploymentDate.ToString("dd/MM/yyyy", au);
        var applied = EmailSignature.Apply(body.ToString(), choice ?? ImageChoice(signature, versionText));
        return new MailDraft
        {
            To = addresses.Apptrain ?? "",
            Cc = EmailAddressList.Normalize(addresses.ApptrainCc),
            Subject = subject,
            HtmlBody = applied.Html,
            PreserveOutlookDefaultSignature = applied.PreserveOutlookDefault
        };
    }

    public static string ReallocationSubject(ReallocationTemplate template) => template switch
    {
        ReallocationTemplate.NotYetCompetent => "Student Class Re-allocation — not yet competent",
        ReallocationTemplate.MissedClassGroupMovedOn => "Student Class Re-allocation — missed class",
        ReallocationTemplate.PracticalComponentIncomplete => "Student Class Re-allocation — practical component",
        ReallocationTemplate.Other => "Student Class Re-allocation — other",
        _ => "Student Class Re-allocation"
    };

    public static MailDraft ReallocationDraft(
        StudentProfile student,
        ReallocationTemplate template,
        string versionText,
        byte[]? signature,
        EmailSettingsAddresses? addresses = null,
        EmailSignatureChoice? choice = null)
    {
        var studentFull = (student.GivenName + " " + student.FamilyName).Trim();
        if (string.IsNullOrWhiteSpace(studentFull)) studentFull = "the student";
        var employerName = (student.EmployerGivenName + " " + student.EmployerSurname).Trim();
        if (string.IsNullOrWhiteSpace(employerName)) employerName = student.EmployerName?.Trim() ?? "";
        var safeStudent = WebUtility.HtmlEncode(studentFull);
        var safeEmployer = WebUtility.HtmlEncode(employerName);
        var greeting = string.IsNullOrWhiteSpace(employerName)
            ? "<p>Hello " + safeStudent + ",</p>"
            : "<p>Hello " + safeStudent + " and " + safeEmployer + ",</p>";
        var body = greeting + template switch
        {
            ReallocationTemplate.NotYetCompetent =>
                "<p>Please be advised that as " + safeStudent + " is not yet competent for a unit they have studied, they will be re-allocated to another group to proceed.</p>" +
                "<p>" + safeStudent + " <strong>IS NOT</strong> to attend in their current group until they have received a confirmation email for their new group allocation.</p>",
            ReallocationTemplate.MissedClassGroupMovedOn =>
                "<p>Please be advised that as " + safeStudent + " has missed attending class, their group has moved on, and they <strong>ARE NOT</strong> to attend in their current group until they have received a confirmation email for their new group allocation.</p>",
            ReallocationTemplate.PracticalComponentIncomplete =>
                "<p>As " + safeStudent + " is yet to complete the practical component for a unit, they may be required to attend trade school for 2 days a week in the future to have this component completed.</p>" +
                "<p>" + safeStudent + " should attend class as usual and wait for a confirmation email for further details.</p>",
            ReallocationTemplate.Other =>
                "<p>Please be advised that " + safeStudent + " will be re-allocated to another group to proceed.</p>" +
                "<p>" + safeStudent + " <strong>IS NOT</strong> to attend in their current group until they have received a confirmation email for their new group allocation.</p>" +
                "<p><strong>Reason for re-allocation:</strong></p>" +
                "<p>[Enter reason here]</p>",
            _ =>
                "<p>Please be advised that " + safeStudent + " will be re-allocated to another group to proceed.</p>" +
                "<p>" + safeStudent + " <strong>IS NOT</strong> to attend in their current group until they have received a confirmation email for their new group allocation.</p>"
        };
        var applied = EmailSignature.Apply(body, choice ?? ImageChoice(signature, versionText));
        var to = string.Join(";", new[] { student.PersonalEmail, student.EmployerEmail }
            .Select(s => (s ?? "").Trim())
            .Where(s => s.Length > 0));
        var cc = EmailAddressList.Merge(
            OrgPresets.Get(OrgPresets.SrReallocationCc),   // EHA-63: VU installer only (the same addresses as before); blank in the generic build
            addresses?.TradesCc,
            addresses?.AdminCc);
        return new MailDraft
        {
            To = to,
            Cc = cc,
            Subject = ReallocationSubject(template),
            HtmlBody = applied.Html,
            PreserveOutlookDefaultSignature = applied.PreserveOutlookDefault
        };
    }

    private static EmailSignatureChoice ImageChoice(byte[]? signature, string versionText) =>
        new()
        {
            Mode = EmailSignatureMode.Image,
            ImageBytes = signature,
            VersionText = versionText
        };
}
