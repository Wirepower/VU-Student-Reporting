namespace VUSR.SharePoint.Core;

/// <summary>4.0.0 (Frank Offer, SR settings audit decisions 2 and 4, 29 Nov 2026): which Student Reporting settings are shown.</summary>
public static class SrSettingsVisibility
{
    /// <summary>Decision 2: "SharePoint folder for Authority to Sit letters" is shown only when the Hub stores its data in SharePoint.
    /// On SQL Server (and the local or network-drive stores) letters never go to a SharePoint folder, so the setting is hidden.</summary>
    public static bool ShowSharePointAtsFolder(bool sharePointStorage) => sharePointStorage;

    /// <summary>Decision 4: "Ask before sending more than one email" is shown only when this person's email delivery is Send automatically.
    /// With Generate email every email opens as an Outlook draft, so the question never applies.</summary>
    public static bool ShowConfirmBulk(string? emailDelivery) => EmailDeliveryOptions.IsSendAutomatically(emailDelivery);

    public const string DeliveryLine = "Email delivery (Generate email or Send automatically) is the Electrotechnology Hub per-person setting in Settings › Email › Email delivery. Student Reporting uses it.";
    public const string ConfirmBulkHidden = " \"Ask before sending more than one email\" shows here only when your email delivery is Send automatically.";
}
