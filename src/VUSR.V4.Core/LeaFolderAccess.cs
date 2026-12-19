namespace VUSR.SharePoint.Core;

/// <summary>The SharePoint library folder URL for Authority to Sit PDFs, or the local output folder when SharePoint is not configured.</summary>
public static class LeaFolderAccess
{
    public const string NotConfiguredNote = "SharePoint is not configured, so the local PDF folder was opened instead.";

    public static bool IsConfigured(string? siteUrl, bool sampleOrOffline) =>
        !sampleOrOffline && !string.IsNullOrWhiteSpace(siteUrl);

    /// <summary>Browser URL for the LEA Authorisation Forms folder in the SAR_LeaForms library on the configured site.</summary>
    public static string? BrowserUrl(string? siteUrl, string? folderName = null)
    {
        if (string.IsNullOrWhiteSpace(siteUrl)) return null;
        var site = siteUrl.Trim().TrimEnd('/');
        if (!Uri.TryCreate(site, UriKind.Absolute, out var uri)) return null;
        var folder = LeaFolderNames.Sanitize(folderName);
        var library = SharePointSchema.LeaFormsLibrary;
        var idPath = uri.AbsolutePath.TrimEnd('/') + "/" + library + "/" + folder;
        return site + "/" + library + "/Forms/AllItems.aspx?id=" + Uri.EscapeDataString(idPath);
    }

    public static string LocalDirectory(string? configuredPath) => LeaFolderNames.LocalFallbackDirectory(configuredPath);
}
