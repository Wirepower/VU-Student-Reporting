namespace VUSR.SharePoint.Core;

/// <summary>Hub 4.0.0 (Frank Offer, 29 Nov 2026): the organisation-wide email send mode, read by every screen that makes an email. The Hub sets
/// <see cref="Resolver"/> from the saved setting (Owner and Managers choose it, Users, Settings). It returns true for Send automatically, false for
/// Open as drafts, and null when nothing is saved for that email type yet, so the way the email worked before still applies.</summary>
public static class OrgEmailMode
{
    public static Func<string, bool?> Resolver { get; set; } = _ => null;
    /// <summary>The saved choice for an email type, or null when none is saved.</summary>
    public static bool? For(string? type) { if (string.IsNullOrEmpty(type)) return null; try { return Resolver(type); } catch { return null; } }
    /// <summary>True to send, false to open a draft: the saved choice, else <paramref name="before"/> (how it worked before the setting existed).</summary>
    public static bool IsSend(string type, bool before) => For(type) ?? before;
    /// <summary>True when the organisation setting decides, so a per-person or per-PC choice must not be offered.</summary>
    public static bool IsSet(string type) => For(type) is not null;
    public const string SetByText = "Set by the Owner and Managers for everyone (Users, Email send mode).";
}
