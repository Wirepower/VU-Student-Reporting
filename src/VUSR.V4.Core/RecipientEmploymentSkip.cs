namespace VUSR.SharePoint.Core;

/// <summary>
/// A ticked student who must not be sent a notice because of the same
/// employment-status flags V3.2 stores (not employed, or incorrect details).
/// </summary>
public sealed record SkippedRecipient(string StudentId, string Label, string Reason);

/// <summary>
/// Send-or-skip result for one Submit: drafts are created only for <see cref="Send"/>.
/// </summary>
public sealed record RecipientSendPlan(
    IReadOnlyList<StudentProfile> Send,
    IReadOnlyList<SkippedRecipient> Skipped);

/// <summary>
/// Checks each ticked student's employment status before a notice is sent.
/// </summary>
public static class RecipientEmploymentSkip
{
    public const string IncorrectEmployerDetails = "Incorrect employer details";
    public const string NotCurrentlyEmployed = "Not currently employed";

    public static bool IsNotCurrentlyEmployed(string? employmentStatus) =>
        string.Equals(employmentStatus, SpecialEmails.EmploymentStatusUnemployed, StringComparison.OrdinalIgnoreCase);

    public static bool IsIncorrectEmployerDetails(string? employmentStatus) =>
        string.Equals(employmentStatus, SpecialEmails.EmploymentStatusIncorrectDetails, StringComparison.OrdinalIgnoreCase);

    /// <summary>Reason to skip, or null if this student can be sent a notice.</summary>
    public static string? Reason(StudentProfile? profile)
    {
        if (profile is null) return null;
        if (IsNotCurrentlyEmployed(profile.EmploymentStatus)) return NotCurrentlyEmployed;
        if (IsIncorrectEmployerDetails(profile.EmploymentStatus)) return IncorrectEmployerDetails;
        return null;
    }

    public static string Label(StudentProfile profile)
    {
        ArgumentNullException.ThrowIfNull(profile);
        var name = string.Join(" ", new[] { profile.GivenName, profile.FamilyName }
            .Where(part => !string.IsNullOrWhiteSpace(part)));
        var id = profile.StudentId?.Trim() ?? "";
        if (name.Length == 0) return id;
        return string.IsNullOrWhiteSpace(id) ? name : name + " (" + id + ")";
    }

    public static RecipientSendPlan Plan(IEnumerable<StudentProfile> recipients)
    {
        var send = new List<StudentProfile>();
        var skipped = new List<SkippedRecipient>();
        foreach (var profile in recipients ?? Array.Empty<StudentProfile>())
        {
            var reason = Reason(profile);
            if (reason is null)
                send.Add(profile);
            else
                skipped.Add(new SkippedRecipient(profile.StudentId, Label(profile), reason));
        }
        return new RecipientSendPlan(send, skipped);
    }

    /// <summary>Modal text the teacher must acknowledge with OK before any remaining drafts open.</summary>
    public static string AcknowledgementText(RecipientSendPlan plan)
    {
        ArgumentNullException.ThrowIfNull(plan);
        if (plan.Skipped.Count == 0) return "";

        var lines = new List<string>();
        lines.Add(plan.Skipped.Count == 1
            ? "This student will not be sent a notice:"
            : "These students will not be sent a notice:");
        lines.Add("");
        foreach (var skipped in plan.Skipped)
            lines.Add(skipped.Label + " — " + skipped.Reason);
        lines.Add("");
        lines.Add(plan.Skipped.Count == 1
            ? "No email will be created for this student or their employer."
            : "No email will be created for these students or their employers.");
        if (plan.Send.Count > 0)
        {
            lines.Add("");
            lines.Add(plan.Send.Count == 1
                ? "A notice for the other selected student will be opened after you press OK."
                : "Notices for the other selected students will be opened after you press OK.");
        }
        return string.Join(Environment.NewLine, lines);
    }
}
