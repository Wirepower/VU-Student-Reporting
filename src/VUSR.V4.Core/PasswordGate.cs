using System.Text.RegularExpressions;

namespace VUSR.SharePoint.Core;

public enum UlAccess
{
    None,
    Settings,
    Owner
}

public readonly record struct UlAttempt(string Message, UlAccess Access);

/// <summary>
/// UL and unit-tick password gates. The built-in Settings password and the
/// built-in Owner/Admin password (both taken from V3.2 at build time) are always
/// accepted for their own gates, the same way V3.2's compiled passwords always work.
/// A saved custom value adds a password; it never locks out the built-in default.
/// Entered text is compared after trailing whitespace, CR and LF are trimmed.
/// Comparison is ordinal. Never log or print the built-in values.
/// </summary>
public static class PasswordGate
{
    public static string DefaultSettingsPassword => EmbeddedSettingsDefault() ?? "";
    public static string DefaultPassword => DefaultSettingsPassword;
    public const string IncorrectPasswordMessage = "Incorrect Password, logged in as normal user";
    public const string NormalUserMessage = "Logged in as Normal User";
    public const string AdministratorMessage = "Logged in as Administrator";
    public const string AdminImportsMessage = "Logged in as Administrator — monthly imports only";
    public const string UlPrompt = "Enter your password?";
    public const string UnitTickPromptTitle = "Admin Override Required";
    public const string UnitTickPrompt = "This requires ADMIN authority to override. Input Password";

    public static bool HasEmbeddedSettingsDefault =>
        !string.IsNullOrEmpty(EmbeddedSettingsDefault());

    public static bool HasEmbeddedOwnerDefault =>
        !string.IsNullOrEmpty(EmbeddedOwnerDefault());

    /// <summary>Trim trailing spaces, tabs, CR and LF from what the user typed. Leading characters are kept.</summary>
    public static string? NormalizeEntered(string? entered)
    {
        if (entered is null) return null;
        return entered.TrimEnd(' ', '\t', '\r', '\n');
    }

    /// <summary>
    /// Returns the saved password only when it can actually be used as a login.
    /// Missing, empty, whitespace, or leftover SHA-256 hex values are ignored.
    /// Unknown formats are still treated as a custom saved password.
    /// </summary>
    public static string? UsableSavedPassword(string? saved)
    {
        if (string.IsNullOrWhiteSpace(saved)) return null;
        var value = saved;
        if (Regex.IsMatch(value.Trim(), "^[0-9A-Fa-f]{64}$")) return null;
        return value;
    }

    public static bool HasCustomSettingsPassword(string? saved)
    {
        var usable = UsableSavedPassword(saved);
        return usable is not null && !string.Equals(usable, DefaultSettingsPassword, StringComparison.Ordinal);
    }

    public static bool HasCustomOwnerPassword(string? saved)
    {
        var usable = UsableSavedPassword(saved);
        return usable is not null && !string.Equals(usable, EmbeddedOwnerDefault() ?? "", StringComparison.Ordinal);
    }

    /// <summary>Value to show in the Settings box: custom saved password if present, otherwise the built-in default.</summary>
    public static string CurrentSettingsPassword(string? saved) =>
        UsableSavedPassword(saved) ?? DefaultSettingsPassword;

    public static string? CurrentOwnerPassword(string? saved) =>
        UsableSavedPassword(saved) ?? EmbeddedOwnerDefault();

    public static UlAccess MatchUl(string? entered, string? savedSettingsPassword, string? savedOwnerPassword)
    {
        entered = NormalizeEntered(entered);
        if (entered is null || entered.Length == 0) return UlAccess.None;

        // Built-in passwords always work for their own gates, even when a custom value is saved.
        if (string.Equals(entered, DefaultSettingsPassword, StringComparison.Ordinal))
            return UlAccess.Settings;
        var ownerDefault = EmbeddedOwnerDefault();
        if (ownerDefault is not null && string.Equals(entered, ownerDefault, StringComparison.Ordinal))
            return UlAccess.Owner;

        var customSettings = UsableSavedPassword(savedSettingsPassword);
        if (customSettings is not null && string.Equals(entered, customSettings, StringComparison.Ordinal))
            return UlAccess.Settings;
        var customOwner = UsableSavedPassword(savedOwnerPassword);
        if (customOwner is not null && string.Equals(entered, customOwner, StringComparison.Ordinal))
            return UlAccess.Owner;

        return UlAccess.None;
    }

    /// <summary>
    /// Maps the password dialog's OK/Cancel and the text box value to the entered
    /// password. Cancel (or any non-OK result) returns null. OK returns the box
    /// text with trailing spaces, tabs, CR and LF removed.
    /// </summary>
    public static string? FromDialog(bool accepted, string? rawText)
    {
        if (!accepted) return null;
        return NormalizeEntered(rawText) ?? "";
    }

    /// <summary>
    /// The exact UL-click outcome used by the teacher home screen: which message
    /// to show, and whether to open Settings, the Admin upload screen, or stay a normal user.
    /// <paramref name="fromDialog"/> is the value returned by <see cref="FromDialog"/>.
    /// </summary>
    public static UlAttempt CompleteUl(string? fromDialog, string? savedSettingsPassword, string? savedOwnerPassword)
    {
        if (fromDialog is null || fromDialog.Length == 0)
            return new UlAttempt(NormalUserMessage, UlAccess.None);
        var access = MatchUl(fromDialog, savedSettingsPassword, savedOwnerPassword);
        if (access == UlAccess.None)
            return new UlAttempt(IncorrectPasswordMessage, UlAccess.None);
        if (access == UlAccess.Owner)
            return new UlAttempt(AdminImportsMessage, access);
        return new UlAttempt(AdministratorMessage, access);
    }

    public static bool MatchEither(string? entered, string? savedSettingsPassword, string? savedOwnerPassword) =>
        MatchUl(entered, savedSettingsPassword, savedOwnerPassword) != UlAccess.None;

    public static bool ShouldPersist(string? entered, string? builtInDefault, bool restoreDefault)
    {
        if (restoreDefault) return false;
        if (string.IsNullOrEmpty(entered)) return false;
        return !string.Equals(entered, builtInDefault ?? "", StringComparison.Ordinal);
    }

    public static bool SamePassword(string? a, string? b) =>
        !string.IsNullOrEmpty(a) && !string.IsNullOrEmpty(b) && string.Equals(a, b, StringComparison.Ordinal);

    public static string? EmbeddedSettingsDefault() => AdminEmbeddedPasswords.SettingsDefault;

    public static string? EmbeddedOwnerDefault() => AdminEmbeddedPasswords.OwnerDefault;
}
