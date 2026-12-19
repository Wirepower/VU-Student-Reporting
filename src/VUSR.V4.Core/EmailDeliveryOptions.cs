using System.Text.Json;
using System.Text.Json.Serialization;

namespace VUSR.SharePoint.Core;

/// <summary>
/// Per-install email delivery choice. Generate (open an Outlook draft) is the default.
/// Send automatically uses Outlook MailItem.Send. Stored only on this Windows user and PC,
/// never in SharePoint or shared settings.
/// </summary>
public static class EmailDeliveryOptions
{
    public const string Generate = "Generate";
    public const string SendAutomatically = "SendAutomatically";

    public const string GenerateLabel = "Generate email (open Outlook draft)";
    public const string SendAutomaticallyLabel = "Send automatically";

    public static IReadOnlyList<string> Labels { get; } = new[] { GenerateLabel, SendAutomaticallyLabel };

    public static bool IsSendAutomatically(string? mode) =>
        Normalize(mode) == SendAutomatically;

    public static string Normalize(string? mode)
    {
        var value = (mode ?? "").Trim();
        if (value.Equals(SendAutomatically, StringComparison.OrdinalIgnoreCase) ||
            value.Equals(SendAutomaticallyLabel, StringComparison.OrdinalIgnoreCase) ||
            value.Equals("Send", StringComparison.OrdinalIgnoreCase) ||
            value.Equals("Auto", StringComparison.OrdinalIgnoreCase) ||
            value.Equals("Auto-send", StringComparison.OrdinalIgnoreCase))
            return SendAutomatically;
        return Generate;
    }

    public static string Label(string? mode) =>
        IsSendAutomatically(mode) ? SendAutomaticallyLabel : GenerateLabel;

    public static string FromLabel(string? label) => Normalize(label);
}

/// <summary>Local, per-install options that must not be written to SharePoint.</summary>
public sealed class LocalInstallSettings
{
    public string EmailDelivery { get; set; } = EmailDeliveryOptions.Generate;
    /// <summary>When sending automatically, ask “Send N emails now?” if more than one email would go out. Default on.</summary>
    public bool ConfirmBulkSend { get; set; } = true;

    [JsonIgnore]
    public bool SendAutomatically => EmailDeliveryOptions.IsSendAutomatically(EmailDelivery);
}

public sealed class LocalInstallSettingsStore
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        WriteIndented = true,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

    private readonly string _filePath;

    public LocalInstallSettingsStore(string? filePath = null)
    {
        _filePath = filePath ?? AppPaths.InstallSettingsFile;
    }

    public string FilePath => _filePath;

    public LocalInstallSettings Load()
    {
        try
        {
            if (!File.Exists(_filePath))
                return new LocalInstallSettings();
            var json = File.ReadAllText(_filePath);
            var loaded = JsonSerializer.Deserialize<LocalInstallSettings>(json, JsonOptions);
            if (loaded is null) return new LocalInstallSettings();
            loaded.EmailDelivery = EmailDeliveryOptions.Normalize(loaded.EmailDelivery);
            return loaded;
        }
        catch
        {
            return new LocalInstallSettings();
        }
    }

    public void Save(LocalInstallSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        var directory = Path.GetDirectoryName(_filePath);
        if (!string.IsNullOrEmpty(directory))
            Directory.CreateDirectory(directory);
        var copy = new LocalInstallSettings
        {
            EmailDelivery = EmailDeliveryOptions.Normalize(settings.EmailDelivery),
            ConfirmBulkSend = settings.ConfirmBulkSend
        };
        var tmp = _filePath + ".tmp";   // code review 5 Dec 2026: no cut-off file after an interrupted save
        File.WriteAllText(tmp, JsonSerializer.Serialize(copy, JsonOptions));
        File.Move(tmp, _filePath, overwrite: true);
        try { Saved?.Invoke(copy); } catch (Exception ignoredEx) { VUSR.SharePoint.Core.SrIgnored.Note("StudentReporting.Core", "Handled and carried on (EmailDeliveryOptions.cs line 103)", ignoredEx); }
    }

    /// <summary>5.0.0: raised after the per-PC Student Reporting install options are written.</summary>
    public static event Action<LocalInstallSettings>? Saved;
}

