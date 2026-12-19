namespace VUSR.SharePoint.Core;

/// <summary>
/// Resolves Exemplar JAR login credentials.
/// Order: EXEMPLAR_API_USERNAME / EXEMPLAR_API_PASSWORD, then saved Settings (DPAPI), then the embedded default.
/// </summary>
public static class ExemplarCredentialSource
{
    public static (string? Username, string? Password) FromEnvironment()
    {
        var username = Environment.GetEnvironmentVariable("EXEMPLAR_API_USERNAME")?.Trim();
        var password = Environment.GetEnvironmentVariable("EXEMPLAR_API_PASSWORD");
        if (string.IsNullOrWhiteSpace(username)) username = null;
        if (string.IsNullOrWhiteSpace(password)) password = null;
        return (username, password);
    }

    /// <summary>Login credentials: env, then saved settings, then embedded default.</summary>
    public static (string? Username, string? Password) Resolve(string? savedUsername, string? savedPassword)
    {
        var (envUser, envPass) = FromEnvironment();
        var username = First(envUser, savedUsername, EmbeddedUsername());
        var password = First(envPass, savedPassword, EmbeddedPassword());
        return (username, password);
    }

    /// <summary>
    /// Values to show on the Settings form: saved override if set, otherwise the embedded default.
    /// Environment overrides are not copied into the boxes. Never use this for logging.
    /// </summary>
    public static (string? Username, string? Password) ForSettingsDisplay(string? savedUsername, string? savedPassword)
    {
        var username = First(savedUsername, EmbeddedUsername());
        var password = First(savedPassword, EmbeddedPassword());
        return (username, password);
    }

    public static bool HasEmbeddedDefault =>
        !string.IsNullOrEmpty(EmbeddedUsername()) && !string.IsNullOrEmpty(EmbeddedPassword());

    public static bool MatchesEmbedded(string? username, string? password) =>
        string.Equals(username ?? "", EmbeddedUsername() ?? "", StringComparison.Ordinal)
        && string.Equals(password ?? "", EmbeddedPassword() ?? "", StringComparison.Ordinal);

    public static string? EmbeddedUsername() => ExemplarEmbeddedCredentials.Username;
    public static string? EmbeddedPassword() => ExemplarEmbeddedCredentials.Password;

    /// <summary>True when Settings is using the built-in login, not a saved or typed override.
    /// An empty password with the built-in (or empty) username also counts, so the box can stay empty instead of holding the built-in secret.</summary>
    public static bool IsBuiltInForDisplay(string? username, string? password, bool restoreToBuiltIn = false)
    {
        if (!HasEmbeddedDefault) return false;
        if (restoreToBuiltIn) return true;
        if (string.IsNullOrEmpty(password))
            return string.IsNullOrEmpty(username) || string.Equals((username ?? "").Trim(), EmbeddedUsername() ?? "", StringComparison.Ordinal);
        return MatchesEmbedded(username, password);
    }

    /// <summary>Password text the Settings box may show in plain text. Null when the built-in default is in use or the box is empty.
    /// Never returns the embedded secret. Never use this for logging.</summary>
    public static string? RevealablePassword(string? username, string? password, bool restoreToBuiltIn = false)
    {
        if (IsBuiltInForDisplay(username, password, restoreToBuiltIn)) return null;
        return string.IsNullOrEmpty(password) ? null : password;
    }

    /// <summary>
    /// Saved Settings should store a DPAPI override only when the user entered a login
    /// that is not the built-in default. Empty or "use built-in default" clears the override.
    /// </summary>
    public static bool ShouldPersistAsOverride(string? username, string? password, bool useBuiltInDefault)
    {
        if (useBuiltInDefault) return false;
        if (string.IsNullOrWhiteSpace(username) || string.IsNullOrWhiteSpace(password)) return false;
        return !MatchesEmbedded(username, password);
    }

    private static string? First(params string?[] values)
    {
        foreach (var value in values)
        {
            if (!string.IsNullOrWhiteSpace(value)) return value;
        }
        return null;
    }
}
