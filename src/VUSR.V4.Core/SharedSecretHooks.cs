namespace VUSR.SharePoint.Core;

/// <summary>1.0.0: optional Hub hooks so Settings password, Owner/Admin password and Exemplar login
/// overrides are stored on SharePoint (encrypted) when the timetable is connected. Local DPAPI remains
/// the store when SharePoint is not connected, and after a successful shared save only the Exemplar session token stays local.</summary>
public static class SharedSecretHooks
{
    /// <summary>True when the Hub is connected to SharePoint (or a FakeSharePoint test store marked live).</summary>
    public static Func<bool>? IsSharePointConnected { get; set; }
    /// <summary>Returns the shared overrides (already decrypted). Null means no shared override is stored.</summary>
    public static Func<ExemplarSecrets?>? LoadShared { get; set; }
    /// <summary>Writes the shared overrides. Returns null on success, or an error message that must not contain secret values.</summary>
    public static Func<ExemplarSecrets, bool, string?>? SaveShared { get; set; }

    public static bool SharePointConnected => IsSharePointConnected?.Invoke() == true;

    public static ExemplarSecrets Overlay(ExemplarSecrets local)
    {
        var shared = LoadShared?.Invoke();
        if (shared is null) return local;
        return new ExemplarSecrets
        {
            Token = local.Token,
            Username = First(shared.Username, local.Username),
            Password = First(shared.Password, local.Password),
            SettingsPassword = First(shared.SettingsPassword, local.SettingsPassword),
            OwnerPassword = First(shared.OwnerPassword, local.OwnerPassword)
        };
    }

    public static ExemplarSecrets LocalAfterSharedSave(ExemplarSecrets current) => new()
    {
        Token = current.Token
        // Password and login overrides now live on SharePoint. The session token stays on this computer.
    };

    static string? First(string? a, string? b) => string.IsNullOrWhiteSpace(a) ? b : a;
}
