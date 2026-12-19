using System.Text.Json;

namespace VUSR.SharePoint.Core;

/// <summary>
/// Loads and saves qualifications in SAR_Qualifications (SharePoint list, or a JSON list in Offline test mode).
/// A missing list, or a list without UEE30820, falls back to the built-in UEE30820 rules (same as test17).
/// </summary>
public static class QualificationStore
{
    public static async Task<IReadOnlyList<QualificationDefinition>> LoadAllAsync(ISiteStore store, CancellationToken ct = default)
    {
        var saved = new List<QualificationDefinition>();
        try
        {
            if (await store.ExistsAsync(SharePointSchema.Qualifications, ct).ConfigureAwait(false))
            {
                var rows = await store.GetItemsAsync(SharePointSchema.Qualifications, ct).ConfigureAwait(false);
                foreach (var row in rows)
                {
                    var q = Qualifications.FromRow(row);
                    if (q is null) continue;
                    // A saved row with no units (for example a hand-edited list) keeps the built-in UEE30820 units.
                    if (q.IsUee30820 && q.Units.Count == 0)
                        q = q.With(units: Qualifications.Uee30820.Units);
                    saved.Add(q);
                }
            }
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            LeaLog.Write("Qualifications list could not be read; using built-in UEE30820 rules. " + ex.GetType().Name);
        }
        return Qualifications.WithUee30820(saved);
    }

    public static async Task<QualificationResolution> ResolveAsync(ISiteStore store, string? courseCode, CancellationToken ct = default)
    {
        var all = await LoadAllAsync(store, ct).ConfigureAwait(false);
        var resolved = Qualifications.Resolve(courseCode, all);
        if (resolved.FellBack) LeaLog.Write(resolved.LogMessage);
        return resolved;
    }

    public static async Task SaveAsync(ISiteStore store, QualificationDefinition q, CancellationToken ct = default)
    {
        await EnsureListAsync(store, SharePointSchema.Qualifications, ct).ConfigureAwait(false);
        var fields = Qualifications.ToFields(q);
        var existing = await FindAsync(store, q.Code, ct).ConfigureAwait(false);
        if (existing is not null && existing.TryGetValue("ID", out var id) && id is not null)
            await store.UpdateItemFieldsAsync(SharePointSchema.Qualifications, id, fields, ct).ConfigureAwait(false);
        else
            await store.AddItemsAsync(SharePointSchema.Qualifications, new[] { fields }, ct).ConfigureAwait(false);
    }

    /// <summary>Deletes a saved qualification. UEE30820 cannot be deleted (Restore resets it instead).</summary>
    public static async Task<bool> DeleteAsync(ISiteStore store, string code, CancellationToken ct = default)
    {
        if (string.Equals(Qualifications.NormalizeCode(code), Qualifications.Uee30820Code, StringComparison.Ordinal)) return false;
        var existing = await FindAsync(store, code, ct).ConfigureAwait(false);
        if (existing is null || !existing.TryGetValue("ID", out var id) || id is null) return false;
        await store.DeleteItemsAsync(SharePointSchema.Qualifications, new[] { id }, ct).ConfigureAwait(false);
        return true;
    }

    private static async Task<IReadOnlyDictionary<string, object?>?> FindAsync(ISiteStore store, string code, CancellationToken ct)
    {
        if (!await store.ExistsAsync(SharePointSchema.Qualifications, ct).ConfigureAwait(false)) return null;
        var rows = await store.GetItemsAsync(SharePointSchema.Qualifications, ct).ConfigureAwait(false);
        var needle = Qualifications.NormalizeCode(code);
        return rows.FirstOrDefault(r => Qualifications.FromRow(r) is { } q && Qualifications.NormalizeCode(q.Code) == needle);
    }

    internal static async Task EnsureListAsync(ISiteStore store, string title, CancellationToken ct)
    {
        if (await store.ExistsAsync(title, ct).ConfigureAwait(false)) return;
        var list = SharePointSchema.FindList(title) ?? throw new InvalidOperationException(title + " is not in the schema.");
        await store.CreateListAsync(list, ct).ConfigureAwait(false);
    }
}

/// <summary>
/// Unit ticks for units that are not one of the 29 fixed UEE30820 StudentLogs columns. Stored in
/// SAR_StudentUnitFlags as one row per student: Student ID + a JSON object of code to true/false.
/// UEE30820 ticks stay in the StudentLogs columns exactly as in test17.
/// </summary>
public static class StudentUnitFlagsStore
{
    public const string FlagsField = "UnitFlags";

    public static Dictionary<string, bool> Parse(string? json)
    {
        var map = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        if (string.IsNullOrWhiteSpace(json)) return map;
        try
        {
            var raw = JsonSerializer.Deserialize<Dictionary<string, bool>>(json);
            if (raw is not null)
                foreach (var pair in raw)
                    if (!string.IsNullOrWhiteSpace(pair.Key))
                        map[Qualifications.NormalizeCode(pair.Key)] = pair.Value;
        }
        catch (JsonException ignoredEx) { VUSR.SharePoint.Core.SrIgnored.Note("StudentReporting.Core", "Handled and carried on (QualificationStore.cs line 103)", ignoredEx); }
        return map;
    }

    public static string Serialize(IReadOnlyDictionary<string, bool> flags) =>
        JsonSerializer.Serialize(flags
            .Where(p => !Qualifications.IsFixedColumn(p.Key))
            .OrderBy(p => p.Key, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(p => Qualifications.NormalizeCode(p.Key), p => p.Value));

    public static async Task<Dictionary<string, bool>> LoadAsync(ISiteStore store, string studentId, CancellationToken ct = default)
    {
        var row = await FindAsync(store, studentId, ct).ConfigureAwait(false);
        return Parse(row is null ? null : Text(row, FlagsField));
    }

    /// <summary>Sets one extra-unit tick. Fixed UEE30820 columns are refused (they stay on StudentLogs).</summary>
    public static async Task SetAsync(ISiteStore store, string studentId, string code, bool value, CancellationToken ct = default)
    {
        if (Qualifications.IsFixedColumn(code))
            throw new InvalidOperationException(code + " is stored on StudentLogs, not SAR_StudentUnitFlags.");
        var current = await LoadAsync(store, studentId, ct).ConfigureAwait(false);
        current[Qualifications.NormalizeCode(code)] = value;
        await SaveAllAsync(store, studentId, current, ct).ConfigureAwait(false);
    }

    public static async Task SaveAllAsync(ISiteStore store, string studentId, IReadOnlyDictionary<string, bool> flags, CancellationToken ct = default)
    {
        await QualificationStore.EnsureListAsync(store, SharePointSchema.StudentUnitFlags, ct).ConfigureAwait(false);
        var sid = StudentId.Normalize(studentId);
        var fields = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["Title"] = sid,
            ["Student ID"] = sid,
            [FlagsField] = Serialize(flags)
        };
        var row = await FindAsync(store, sid, ct).ConfigureAwait(false);
        if (row is not null && row.TryGetValue("ID", out var id) && id is not null)
            await store.UpdateItemFieldsAsync(SharePointSchema.StudentUnitFlags, id, fields, ct).ConfigureAwait(false);
        else
            await store.AddItemsAsync(SharePointSchema.StudentUnitFlags, new[] { fields }, ct).ConfigureAwait(false);
    }

    public static async Task<IReadOnlyList<IReadOnlyDictionary<string, object?>>> AllRowsAsync(ISiteStore store, CancellationToken ct = default)
    {
        if (!await store.ExistsAsync(SharePointSchema.StudentUnitFlags, ct).ConfigureAwait(false))
            return Array.Empty<IReadOnlyDictionary<string, object?>>();
        return await store.GetItemsAsync(SharePointSchema.StudentUnitFlags, ct).ConfigureAwait(false);
    }

    private static async Task<IReadOnlyDictionary<string, object?>?> FindAsync(ISiteStore store, string studentId, CancellationToken ct)
    {
        var sid = StudentId.Normalize(studentId);
        var rows = await AllRowsAsync(store, ct).ConfigureAwait(false);
        return rows.FirstOrDefault(r => StudentId.Normalize(Text(r, "Student ID")) == sid);
    }

    internal static string Text(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) ? value?.ToString()?.Trim() ?? "" : "";
}

/// <summary>Copies settings with a different Exemplar qualification ID (blank keeps the Exemplar tab value).</summary>
public static class AppSettingsCopy
{
    public static AppSettings ForQualification(AppSettings settings, string? exemplarQualificationId)
    {
        if (string.IsNullOrWhiteSpace(exemplarQualificationId) ||
            string.Equals(exemplarQualificationId.Trim(), settings.ExemplarQualificationId?.Trim(), StringComparison.OrdinalIgnoreCase))
            return settings;
        return new AppSettings
        {
            SharePointSiteUrl = settings.SharePointSiteUrl,
            TenantId = settings.TenantId,
            ClientId = settings.ClientId,
            ExemplarApiBaseUrl = settings.ExemplarApiBaseUrl,
            ExemplarQualificationId = exemplarQualificationId.Trim(),
            LeaOutputPath = settings.LeaOutputPath,
            LeaSharePointFolder = settings.LeaSharePointFolder,
            GitHubRepo = settings.GitHubRepo,
            OfflineTestMode = settings.OfflineTestMode,
            SignatureMode = settings.SignatureMode,
            ImportedSignatureName = settings.ImportedSignatureName,
            SettingsPassword = settings.SettingsPassword,
            OwnerPassword = settings.OwnerPassword,
            ExemplarApiToken = settings.ExemplarApiToken,
            ExemplarApiUsername = settings.ExemplarApiUsername,
            ExemplarApiPassword = settings.ExemplarApiPassword
        };
    }
}
