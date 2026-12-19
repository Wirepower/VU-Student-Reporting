using System.Text.Json;
using System.Text.Json.Nodes;

namespace VUSR.SharePoint.Core;

/// <summary>EHA-63 (Frank, 5 Dec 2026): the organisation installer's presets.json, as Student Reporting reads it (this project has no link
/// to VuTimetable.Domain, whose PresetValues reads the same file). Only the VU installer writes these keys. The generic installer, the zips,
/// the repository and the Source zip carry none, so every value here is blank there.</summary>
public static class OrgPresets
{
    /// <summary>The built-in Exemplar login and the Settings/Owner passwords, base64 of the same lightly obfuscated bytes as before.</summary>
    public const string BuiltInExemplarUser = "BuiltInExemplarUser", BuiltInExemplarPassword = "BuiltInExemplarPassword",
        BuiltInSettingsPassword = "BuiltInSettingsPassword", BuiltInOwnerPassword = "BuiltInOwnerPassword";
    /// <summary>Student Reporting email defaults (the old Defaults/EmailSettings.csv rows), the re-allocation and LEA Cc, the test student's emails.</summary>
    public const string SrEmailAdmin = "SrEmailAdmin", SrEmailApptrain = "SrEmailApptrain", SrEmailTrades = "SrEmailTrades",
        SrReallocationCc = "SrReallocationCc", LeaAdminCc = "LeaAdminCc", TestStudentEmail = "TestStudentEmail", TestStudentDepartmentEmail = "TestStudentDepartmentEmail";

    static IReadOnlyDictionary<string, string>? _values;
    public static void Use(IReadOnlyDictionary<string, string>? values) => _values = values ?? new Dictionary<string, string>();
    /// <summary>The preset text, or "" when there is none (generic build).</summary>
    public static string Get(string key) => (_values ??= Read(AppContext.BaseDirectory)).TryGetValue(key, out var v) && !string.IsNullOrWhiteSpace(v) ? v : "";

    /// <summary>A preset holding base64 bytes (the built-in logins), or an empty array.</summary>
    public static byte[] Bytes(string key)
    {
        var v = Get(key);
        if (v.Length == 0) return [];
        try { return Convert.FromBase64String(v); } catch (FormatException) { return []; }
    }

    public static IReadOnlyDictionary<string, string> Read(string? appDir)
    {
        var d = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        try
        {
            if (string.IsNullOrWhiteSpace(appDir)) return d;
            var f = Path.Combine(appDir, "presets.json");
            if (!File.Exists(f) || JsonNode.Parse(File.ReadAllText(f)) is not JsonObject o || (string?)o["Format"] != "ElectrotechnologyHub.Presets") return d;
            foreach (var kv in o) if (kv.Key != "Format" && kv.Value is JsonValue v && v.TryGetValue<string>(out var s)) d[kv.Key] = s.Trim();
            if (o["Presets"] is JsonObject po) foreach (var kv in po) if (kv.Value is JsonValue pv && pv.TryGetValue<string>(out var ps)) d.TryAdd(kv.Key, ps.Trim());
        }
        catch (Exception e) when (e is JsonException or IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException or InvalidOperationException) { }
        return d;
    }
}
