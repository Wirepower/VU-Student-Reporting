namespace VUSR.SharePoint.Core;

/// <summary>3.0.0 L (Frank, 19 Nov 2026): the one-time repair after upgrading. The old template switching bug could copy the SWP/LET or
/// LEP text into Outstanding. An Outstanding that matches a saved SWP/LET or LEP subject or body, or is still on the old wording, gets the
/// new Outstanding default. SWP/LET and LEP that match each other or still match the old V3.2 default get the new defaults. Templates
/// that are clearly different and customised are left alone.</summary>
public static class AuthorityTemplateRepair
{
    public sealed record Result(IReadOnlyList<(LeaEmailTemplate Before, LeaEmailTemplate After)> Changes, IReadOnlyList<string> Lines);

    static string N(string? s) => System.Text.RegularExpressions.Regex.Replace((s ?? "").Trim(), @"\s+", " ");
    static bool Same(string? a, string? b) => N(a).Length > 0 && string.Equals(N(a), N(b), StringComparison.OrdinalIgnoreCase);
    static bool OldV32(LeaEmailTemplate t) => Same(t.Subject, LeaEmailTemplates.DefaultSubject) && Same(t.HtmlBody, LeaEmailTemplates.DefaultBodyHtml);

    public static Result Plan(LeaEmailTemplate? swp, LeaEmailTemplate? lep, LeaEmailTemplate? outstanding)
    {
        var changes = new List<(LeaEmailTemplate, LeaEmailTemplate)>();
        var lines = new List<string>();
        LeaEmailTemplate Fresh(LeaEmailTemplate old) { var d = LeaEmailTemplates.Default(old.Kind); return new LeaEmailTemplate { Kind = d.Kind, Subject = d.Subject, HtmlBody = d.HtmlBody, Cc = old.Cc }; }

        if (outstanding is not null)
        {
            var damaged = new[] { swp, lep }.Any(t => t is not null && (Same(t.Subject, outstanding.Subject) || Same(t.HtmlBody, outstanding.HtmlBody)));
            var oldWording = Same(outstanding.Subject, LeaEmailTemplates.OldOutstandingSubject) || Same(outstanding.HtmlBody, LeaEmailTemplates.OldOutstandingBodyHtml);
            if (damaged || oldWording)
            {
                changes.Add((outstanding, Fresh(outstanding)));
                lines.Add(damaged ? "The Outstanding template had the congratulations wording in it. It was restored to the Outstanding default."
                    : "The Outstanding template was on the old wording. It now uses the new Outstanding default.");
            }
        }
        if (swp is not null && lep is not null)
        {
            var matchEachOther = Same(swp.Subject, lep.Subject) && Same(swp.HtmlBody, lep.HtmlBody);
            foreach (var t in new[] { swp, lep })
                if (matchEachOther || OldV32(t))
                {
                    changes.Add((t, Fresh(t)));
                    lines.Add($"The {(t.Kind == LeaEmailKind.Lep ? "LEP" : "SWP / LET")} template now uses the new default wording.");
                }
        }
        else
            foreach (var t in new[] { swp, lep }.Where(t => t is not null && OldV32(t)))
            {
                changes.Add((t!, Fresh(t!)));
                lines.Add($"The {(t!.Kind == LeaEmailKind.Lep ? "LEP" : "SWP / LET")} template now uses the new default wording.");
            }
        return new Result(changes, lines);
    }

    public static string Message(IReadOnlyList<string> lines) =>
        "Authority to Sit email templates were checked after the update." + Environment.NewLine + Environment.NewLine + string.Join(Environment.NewLine, lines)
        + Environment.NewLine + Environment.NewLine + "The CC addresses were kept. Check them in Settings, Authority Emails.";
}

/// <summary>3.0.0 L: the three Authority email templates being edited. The fix for the switching bug: edits are always captured into the
/// template that is shown (Shown), never into the one just picked, then the picked one is shown.</summary>
public sealed class AuthorityTemplateEdits
{
    public LeaEmailTemplate SwpLet { get; private set; } = LeaEmailTemplates.Default(LeaEmailKind.SwpLet);
    public LeaEmailTemplate Lep { get; private set; } = LeaEmailTemplates.Default(LeaEmailKind.Lep);
    public LeaEmailTemplate Outstanding { get; private set; } = LeaEmailTemplates.Default(LeaEmailKind.Outstanding);
    public LeaEmailKind Shown { get; private set; } = LeaEmailKind.SwpLet;

    public LeaEmailTemplate Get(LeaEmailKind kind) => kind switch { LeaEmailKind.Lep => Lep, LeaEmailKind.Outstanding => Outstanding, _ => SwpLet };

    public void Set(LeaEmailTemplate t)
    {
        if (t.Kind == LeaEmailKind.Lep) Lep = t;
        else if (t.Kind == LeaEmailKind.Outstanding) Outstanding = t;
        else SwpLet = t;
    }

    /// <summary>Stores what is on screen into the shown template.</summary>
    public void Capture(string subject, string body, string cc) =>
        Set(new LeaEmailTemplate { Kind = Shown, Subject = subject, HtmlBody = body, Cc = EmailAddressList.Normalize(cc) });

    /// <summary>Captures the screen into the shown template, then returns the picked one to show.</summary>
    public LeaEmailTemplate SwitchTo(LeaEmailKind kind, string subject, string body, string cc)
    {
        Capture(subject, body, cc);
        Shown = kind;
        return Get(kind);
    }

    /// <summary>Shows a template without capturing (first load, or after Restore).</summary>
    public LeaEmailTemplate Show(LeaEmailKind kind) { Shown = kind; return Get(kind); }

    public IEnumerable<LeaEmailTemplate> All => [SwpLet, Lep, Outstanding];
}
