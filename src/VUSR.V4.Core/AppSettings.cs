using System.Text.Json;
using System.Text.Json.Serialization;

namespace VUSR.SharePoint.Core;

public sealed class AppSettings
{
    public string SharePointSiteUrl { get; set; } = "";
    public string TenantId { get; set; } = "";
    public string ClientId { get; set; } = "";
    public string ExemplarApiBaseUrl { get; set; } = ExemplarProfilingClient.DefaultBaseUrl;
    public string ExemplarQualificationId { get; set; } = "";
    public string LeaOutputPath { get; set; } = "";
    public string LeaSharePointFolder { get; set; } = LeaFolderNames.DefaultFolder;
    public string GitHubRepo { get; set; } = "";
    public bool OfflineTestMode { get; set; }
    /// <summary>Global email signature mode: Image (V3.2 default), Outlook, or None. Cached locally; source of truth is SAR_Settings when available.</summary>
    /// <summary>2.0.0 (Frank, 17 Nov 2026 7:49pm): no preset signature. A fresh install uses None, so the draft opens first and keeps the
    /// person's own Outlook signature. The banner or an imported signature is only used when chosen in Settings, Email.</summary>
    public string SignatureMode { get; set; } = "None";
    public string ImportedSignatureName { get; set; } = "";

    [JsonIgnore]
    public string? SettingsPassword { get; set; }

    [JsonIgnore]
    public string? OwnerPassword { get; set; }

    [JsonIgnore]
    public string? ExemplarApiToken { get; set; }

    [JsonIgnore]
    public string? ExemplarApiUsername { get; set; }

    [JsonIgnore]
    public string? ExemplarApiPassword { get; set; }

    public bool HasLiveConnectionSettings =>
        !string.IsNullOrWhiteSpace(SharePointSiteUrl) &&
        !string.IsNullOrWhiteSpace(TenantId) &&
        !string.IsNullOrWhiteSpace(ClientId);
}

public static class AppPaths
{
    public const string FolderName = "VUStudentReporting-V4";

    public static string Root =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), FolderName);

    /// <summary>
    /// Per-install, per-Windows-user folder that is not roamed and is never synced to SharePoint.
    /// Used for email delivery (Generate vs Send automatically).
    /// </summary>
    public static string LocalRoot =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), FolderName);

    public static string SettingsFile => Path.Combine(Root, "settings.json");
    public static string InstallSettingsFile => Path.Combine(LocalRoot, "install-settings.json");
    public static string ExemplarTokenFile => Path.Combine(Root, "exemplar.token");
    public static string ExemplarLogFile => Path.Combine(Root, "exemplar.log");
    public static string LeaLogFile => Path.Combine(Root, "lea.log");
    public static string TestDataDirectory => Path.Combine(Root, "TestData");
    /// <summary>Local stand-in for the SAR_Imports document library when Offline test mode is on.</summary>
    public static string TestImportsDirectory => Path.Combine(TestDataDirectory, "SAR_Imports");
    /// <summary>Local stand-in for the SAR_Assets library when Offline test mode is on.</summary>
    public static string TestAssetsDirectory => Path.Combine(TestDataDirectory, "SAR_Assets");

    public static string DefaultLeaDirectory => Path.Combine(Root, "LEA Authorisation Forms");
    /// <summary>3.0.0 I: the organisation's default LEA output folder (the VU P: drive folder), set from the VU installer's presets.json.
    /// Null in the generic install, where the default is <see cref="DefaultLeaDirectory"/>. The VU path is not in the source code.</summary>
    public static string? DefaultLeaOutputPath => LeaOutputPaths.PresetPath;

    public static string MsalCacheFile => Path.Combine(Root, "msalcache.bin");
}

public sealed class JsonAppSettingsStore : IAppSettingsStore
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        WriteIndented = true,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

    private readonly string _filePath;
    private readonly ISecretStore? _secrets;

    public JsonAppSettingsStore(string? filePath = null, ISecretStore? secrets = null)
    {
        _filePath = filePath ?? AppPaths.SettingsFile;
        _secrets = secrets;
    }

    public AppSettings Load()
    {
        AppSettings settings;
        try
        {
            if (File.Exists(_filePath))
            {
                var json = File.ReadAllText(_filePath);
                settings = JsonSerializer.Deserialize<AppSettings>(json, JsonOptions) ?? new AppSettings();
            }
            else
            {
                settings = new AppSettings();
            }
        }
        catch (Exception)
        {
            settings = new AppSettings();
        }

        if (_secrets is not null)
        {
            try
            {
                var secrets = _secrets.LoadExemplarSecrets();
                settings.ExemplarApiToken = secrets.Token;
                settings.ExemplarApiUsername = secrets.Username;
                settings.ExemplarApiPassword = secrets.Password;
                settings.SettingsPassword = PasswordGate.UsableSavedPassword(secrets.SettingsPassword);
                settings.OwnerPassword = PasswordGate.UsableSavedPassword(secrets.OwnerPassword);
                var shared = SharedSecretHooks.Overlay(secrets);
                settings.ExemplarApiUsername = FirstSecret(shared.Username, settings.ExemplarApiUsername);
                settings.ExemplarApiPassword = FirstSecret(shared.Password, settings.ExemplarApiPassword);
                settings.SettingsPassword = PasswordGate.UsableSavedPassword(FirstSecret(shared.SettingsPassword, settings.SettingsPassword));
                settings.OwnerPassword = PasswordGate.UsableSavedPassword(FirstSecret(shared.OwnerPassword, settings.OwnerPassword));
            }
            catch
            {
                // Unreadable secret file: leave gate passwords unset so the built-in defaults are used.
            }
        }

        return settings;
    }

    public void Save(AppSettings settings)
    {
        var directory = Path.GetDirectoryName(_filePath);
        if (!string.IsNullOrEmpty(directory))
            Directory.CreateDirectory(directory);

        // Never write the Exemplar token into the plain JSON file.
        var copy = new AppSettings
        {
            SharePointSiteUrl = settings.SharePointSiteUrl?.Trim() ?? "",
            TenantId = settings.TenantId?.Trim() ?? "",
            ClientId = settings.ClientId?.Trim() ?? "",
            ExemplarApiBaseUrl = settings.ExemplarApiBaseUrl?.Trim() ?? "",
            ExemplarQualificationId = settings.ExemplarQualificationId?.Trim() ?? "",
            LeaOutputPath = settings.LeaOutputPath?.Trim() ?? "",
            LeaSharePointFolder = LeaFolderNames.Sanitize(settings.LeaSharePointFolder),
            GitHubRepo = settings.GitHubRepo?.Trim() ?? "",
            OfflineTestMode = settings.OfflineTestMode,
            SignatureMode = string.IsNullOrWhiteSpace(settings.SignatureMode) ? "Image" : settings.SignatureMode,
            ImportedSignatureName = settings.ImportedSignatureName?.Trim() ?? ""
        };

        // Code review 5 Dec 2026: temporary file, then moved over the settings file, so an interrupted save can't leave a cut-off file
        // (Load then fell back to blank settings).
        var tmp = _filePath + ".tmp";
        File.WriteAllText(tmp, JsonSerializer.Serialize(copy, JsonOptions));
        File.Move(tmp, _filePath, overwrite: true);
        var secrets = new ExemplarSecrets
        {
            Token = settings.ExemplarApiToken,
            Username = settings.ExemplarApiUsername,
            Password = settings.ExemplarApiPassword,
            SettingsPassword = settings.SettingsPassword,
            OwnerPassword = settings.OwnerPassword
        };
        if (SharedSecretHooks.SharePointConnected && SharedSecretHooks.SaveShared is { } saveShared)
        {
            var err = saveShared(secrets, false);
            if (!string.IsNullOrEmpty(err))
                throw new InvalidOperationException(err);
            _secrets?.SaveExemplarSecrets(SharedSecretHooks.LocalAfterSharedSave(secrets));
            return;
        }
        _secrets?.SaveExemplarSecrets(secrets);
    }

    static string? FirstSecret(string? a, string? b) => string.IsNullOrWhiteSpace(a) ? b : a;
}

/// <summary>Used by tests and by Linux builds where DPAPI is not available.</summary>
public sealed class PlainFileSecretStore : ISecretStore
{
    private readonly string _filePath;

    public PlainFileSecretStore(string? filePath = null)
    {
        _filePath = filePath ?? AppPaths.ExemplarTokenFile;
    }

    public ExemplarSecrets LoadExemplarSecrets() => ExemplarSecretFile.Read(_filePath, rawText => rawText);

    public void SaveExemplarSecrets(ExemplarSecrets secrets) =>
        ExemplarSecretFile.Write(_filePath, secrets, text => text);
}

/// <summary>Shared on-disk format for Exemplar secrets: JSON bundle, or a legacy raw token string.</summary>
public static class ExemplarSecretFile
{
    public static ExemplarSecrets ReadFromText(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return new ExemplarSecrets();
        var trimmed = raw.Trim();
        if (trimmed.StartsWith('{'))
        {
            try
            {
                return System.Text.Json.JsonSerializer.Deserialize<ExemplarSecrets>(trimmed) ?? new ExemplarSecrets();
            }
            catch
            {
                return new ExemplarSecrets();
            }
        }
        return new ExemplarSecrets { Token = trimmed };
    }

    public static ExemplarSecrets Read(string filePath, Func<string, string?> decode)
    {

        try
        {
            if (!File.Exists(filePath)) return new ExemplarSecrets();
            return ReadFromText(decode(File.ReadAllText(filePath)));
        }
        catch
        {
            return new ExemplarSecrets();
        }
    }

    public static void Write(string filePath, ExemplarSecrets secrets, Func<string, string> encode)
    {
        var directory = Path.GetDirectoryName(filePath);
        if (!string.IsNullOrEmpty(directory))
            Directory.CreateDirectory(directory);

        var empty = string.IsNullOrWhiteSpace(secrets.Token) &&
                    string.IsNullOrWhiteSpace(secrets.Username) &&
                    string.IsNullOrWhiteSpace(secrets.Password) &&
                    string.IsNullOrWhiteSpace(secrets.SettingsPassword) &&
                    string.IsNullOrWhiteSpace(secrets.OwnerPassword);
        if (empty)
        {
            if (File.Exists(filePath)) File.Delete(filePath);
            return;
        }

        var json = System.Text.Json.JsonSerializer.Serialize(secrets);
        File.WriteAllText(filePath, encode(json));
    }
}
