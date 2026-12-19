namespace VUSR.SharePoint.Core;

public enum MailDispatchOutcome
{
    Sent,
    Displayed,
    FailedThenDisplayed,
    Failed
}

public sealed record MailDispatchItem(MailDispatchOutcome Outcome, string? Error = null);

public sealed class MailDispatchResult
{
    public MailDispatchResult(IReadOnlyList<MailDispatchItem> items)
    {
        Items = items ?? Array.Empty<MailDispatchItem>();
    }

    public IReadOnlyList<MailDispatchItem> Items { get; }
    public int Sent => Count(MailDispatchOutcome.Sent);
    public int Displayed => Count(MailDispatchOutcome.Displayed);
    public int FailedThenDisplayed => Count(MailDispatchOutcome.FailedThenDisplayed);
    public int Failed => Count(MailDispatchOutcome.Failed);

    private int Count(MailDispatchOutcome outcome) => Items.Count(i => i.Outcome == outcome);

    /// <summary>Short summary after a Send-automatically batch, for example “Sent 3 emails.” plus any failures.</summary>
    public string SummaryText()
    {
        var parts = new List<string>();
        parts.Add(Sent == 1 ? "Sent 1 email." : "Sent " + Sent + " emails.");
        if (FailedThenDisplayed == 1)
            parts.Add("1 email could not be sent and was opened as a draft instead.");
        else if (FailedThenDisplayed > 1)
            parts.Add(FailedThenDisplayed + " emails could not be sent and were opened as drafts instead.");
        if (Failed == 1)
            parts.Add("1 email could not be sent or opened as a draft.");
        else if (Failed > 1)
            parts.Add(Failed + " emails could not be sent or opened as drafts.");
        var errors = Items.Select(i => i.Error).Where(e => !string.IsNullOrWhiteSpace(e)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        if (errors.Count > 0)
            parts.Add(string.Join(" ", errors));
        return string.Join(" ", parts);
    }
}

/// <summary>In Offline test mode, outgoing Send addresses are limited to the built-in test student and employer.</summary>
public static class TestModeMailGuard
{
    /// <summary>EHA-63: the test student's organisation email comes from the VU installer (presets.json TestStudentEmail), as before there.</summary>
    public static IReadOnlyList<string> AllowedAddresses =>
        new[] { FrankTestStudent.PersonalEmail, FrankTestStudent.EmployerEmail, FrankTestStudent.OrganisationEmail }.Where(a => a.Length > 0).ToArray();

    public static bool IsAllowed(string? address) =>
        AllowedAddresses.Any(a => string.Equals(a, address?.Trim(), StringComparison.OrdinalIgnoreCase));

    public static MailDraft Protect(MailDraft draft)
    {
        ArgumentNullException.ThrowIfNull(draft);
        return new MailDraft
        {
            To = ProtectList(draft.To, fallbackToTestRecipients: true),
            Cc = ProtectList(draft.Cc, fallbackToTestRecipients: false),
            Bcc = ProtectList(draft.Bcc, fallbackToTestRecipients: false),
            Subject = draft.Subject,
            HtmlBody = draft.HtmlBody,
            AttachmentPaths = draft.AttachmentPaths,
            PreserveOutlookDefaultSignature = draft.PreserveOutlookDefaultSignature
        };
    }

    public static string ProtectList(string? text, bool fallbackToTestRecipients)
    {
        var kept = EmailAddressList.Split(text).Where(IsAllowed).ToList();
        if (kept.Count == 0 && fallbackToTestRecipients)
        {
            kept.Add(FrankTestStudent.PersonalEmail);
            kept.Add(FrankTestStudent.EmployerEmail);
        }
        return string.Join("; ", kept);
    }
}

/// <summary>Delivers drafts with Display or Send according to the per-install setting.</summary>
public static class MailDispatch
{
    public static bool ShouldConfirmBulk(LocalInstallSettings settings, int count) =>
        settings is not null && settings.SendAutomatically && settings.ConfirmBulkSend && count > 1;

    public static string BulkConfirmText(int count) =>
        "Send " + count + " emails now?";

    public static MailDraft Prepare(MailDraft draft, bool testMode, bool sending)
    {
        ArgumentNullException.ThrowIfNull(draft);
        return sending && testMode ? TestModeMailGuard.Protect(draft) : draft;
    }

    public static MailDispatchItem DeliverOne(IMailSender sender, MailDraft draft, LocalInstallSettings settings, bool testMode)
    {
        ArgumentNullException.ThrowIfNull(sender);
        ArgumentNullException.ThrowIfNull(draft);
        settings ??= new LocalInstallSettings();
        var sending = settings.SendAutomatically;
        var prepared = Prepare(draft, testMode, sending);
        if (!sending)
        {
            sender.Display(prepared);
            return new MailDispatchItem(MailDispatchOutcome.Displayed);
        }

        try
        {
            sender.Send(prepared);
            return new MailDispatchItem(MailDispatchOutcome.Sent);
        }
        catch (Exception ex)
        {
            try
            {
                sender.Display(prepared);
                return new MailDispatchItem(MailDispatchOutcome.FailedThenDisplayed, ShortError(ex));
            }
            catch (Exception displayEx)
            {
                return new MailDispatchItem(MailDispatchOutcome.Failed, ShortError(ex) + " The draft could not be opened either: " + ShortError(displayEx));
            }
        }
    }

    public static MailDispatchResult DeliverAll(IMailSender sender, IEnumerable<MailDraft> drafts, LocalInstallSettings settings, bool testMode)
    {
        var items = new List<MailDispatchItem>();
        foreach (var draft in drafts ?? Array.Empty<MailDraft>())
            items.Add(DeliverOne(sender, draft, settings, testMode));
        return new MailDispatchResult(items);
    }

    private static string ShortError(Exception ex)
    {
        var message = ex is MailUnavailableException ? ex.Message : (ex.Message ?? "The email could not be sent.");
        // Never echo credentials if a COM error happened to include one.
        if (message.Contains("password", StringComparison.OrdinalIgnoreCase) ||
            message.Contains("token", StringComparison.OrdinalIgnoreCase))
            return "The email could not be sent.";
        return message.Trim();
    }
}
