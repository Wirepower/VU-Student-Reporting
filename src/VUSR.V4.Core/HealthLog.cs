using System.Text.Json;

namespace VUSR.SharePoint.Core;

/// <summary>1.0.0 (Frank Offer, 14 Nov 2026, 10:24pm): the last result of a background call, kept on this PC for Tools, Health
/// (Exemplar lookups, Microsoft Bookings reads, Unit Report imports). No student names, IDs or credentials are written.</summary>
public sealed record HealthLogEntry(DateTimeOffset AtUtc, bool Ok, string Detail);

public static class HealthLog
{
    public const string Exemplar = "Exemplar", Bookings = "Bookings", UnitReport = "UnitReport", Snapshots = "Snapshots";   // 4.0.0 #51
    /// <summary>1.1.0: the last read of the Authority to Sit and Assessment Room Bookings pages (Bookings stays the Resit page).</summary>
    public const string BookingsAuthorityToSit = "Bookings.AuthorityToSit", BookingsAssessmentRooms = "Bookings.AssessmentRooms";
    static readonly object Gate = new();
    static readonly JsonSerializerOptions Json = new(JsonSerializerDefaults.Web) { WriteIndented = true };

    /// <summary>Settable for tests.</summary>
    public static string FilePath { get; set; } = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "VuTimetable", "health-log.json");

    public static void Record(string key, bool ok, string detail, DateTimeOffset? atUtc = null)
    {
        try
        {
            lock (Gate)
            {
                var all = ReadAll();
                all[key] = new HealthLogEntry(atUtc ?? DateTimeOffset.UtcNow, ok, detail.Length > 200 ? detail[..200] : detail);
                Directory.CreateDirectory(Path.GetDirectoryName(FilePath)!);
                File.WriteAllText(FilePath, JsonSerializer.Serialize(all, Json));
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { /* health is a hint, never a failure */ }
    }

    public static HealthLogEntry? Read(string key)
    {
        lock (Gate) return ReadAll().TryGetValue(key, out var e) ? e : null;
    }

    static Dictionary<string, HealthLogEntry> ReadAll()
    {
        try
        {
            return File.Exists(FilePath)
                ? JsonSerializer.Deserialize<Dictionary<string, HealthLogEntry>>(File.ReadAllText(FilePath), Json) ?? new(StringComparer.OrdinalIgnoreCase)
                : new(StringComparer.OrdinalIgnoreCase);
        }
        catch (Exception ex) when (ex is IOException or JsonException or UnauthorizedAccessException) { return new(StringComparer.OrdinalIgnoreCase); }
    }
}
