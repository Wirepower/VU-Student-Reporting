namespace VUSR.SharePoint.Core;

/// <summary>
/// Default SharePoint folder for Authority to Sit PDFs, and sanitising of a teacher-edited name.
/// </summary>
public static class LeaFolderNames
{
    public const string DefaultFolder = "LEA Authorisation Forms";
    public const string SettingsField = "LeaSharePointFolder";

    public static string Sanitize(string? name)
    {
        var text = string.IsNullOrWhiteSpace(name) ? DefaultFolder : name.Trim();
        foreach (var c in Path.GetInvalidFileNameChars())
            text = text.Replace(c, ' ');
        text = text.Replace('/', ' ').Replace('\\', ' ').Trim();
        while (text.Contains("  ", StringComparison.Ordinal))
            text = text.Replace("  ", " ", StringComparison.Ordinal);
        return string.IsNullOrWhiteSpace(text) ? DefaultFolder : text;
    }

    /// <summary>3.0.0 I: the folder letters save to. A saved path is honoured (the V3.2 P: drive path is no longer turned into AppData).
    /// Blank means the organisation default (VU installs: the P: drive folder), else the local AppData folder.</summary>
    public static string LocalFallbackDirectory(string? configuredPath) => LeaOutputPaths.ConfiguredOrDefault(configuredPath);
}
