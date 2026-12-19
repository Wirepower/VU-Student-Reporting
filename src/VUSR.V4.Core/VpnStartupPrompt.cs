namespace VUSR.SharePoint.Core;

/// <summary>19 Dec 2026: startup VPN prompt rule. The prompt is shown only when the SQL settings use the VU VPN; the app starts only when
/// the user clicks Continue.</summary>
public static class VpnStartupPrompt
{
    public const string PromptTitle = "VU Student Reporting V4 — VPN Check";
    public const string HeadingText = "Have you connected to the VPN?";
    public const string BodyText = "If not, please connect to the VU VPN now and click Continue. Otherwise click Exit to close the app.";

    /// <summary><paramref name="continued"/> is asked only when <paramref name="usesVpn"/> is true, and is true only for Continue.</summary>
    public static bool ShouldStart(bool usesVpn, Func<bool> continued) => !usesVpn || continued();
}
