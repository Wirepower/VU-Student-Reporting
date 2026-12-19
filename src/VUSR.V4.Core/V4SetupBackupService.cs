using System.Globalization;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace VUSR.SharePoint.Core;

/// <summary>One setup list inside a V4 setup backup file.</summary>
public sealed class SetupBackupList
{
    public string Name { get; set; } = "";
    public List<Dictionary<string, object?>> Items { get; set; } = [];
}

/// <summary>One branding file (custom VU logo or email signature) inside a V4 setup backup file.</summary>
public sealed class SetupBackupAsset
{
    public string FileName { get; set; } = "";
    public string ContentBase64 { get; set; } = "";
}

/// <summary>A parsed V4 setup backup file, after the allow-list safety filter.</summary>
public sealed class SetupBackupDocument
{
    public int SchemaVersion { get; set; }
    public string ExportedUtc { get; set; } = "";
    public string SourceDatabase { get; set; } = "";
    public List<SetupBackupList> Lists { get; set; } = [];
    public List<SetupBackupAsset> Assets { get; set; } = [];
    /// <summary>Lists in the file that are not setup lists (student / report data or unknown names). Never restored.</summary>
    public List<string> RejectedLists { get; set; } = [];
    /// <summary>Branding files in the file that are not a logo or signature. Never restored.</summary>
    public List<string> RejectedAssets { get; set; } = [];
}

public sealed record SetupExportResult(string Json, int ListCount, int ItemCount, int TeacherCount, int AssetCount)
{
    public string Summary(string database) =>
        $"Backed up {ListCount} setup lists ({ItemCount} items, including {TeacherCount} teachers" +
        (AssetCount > 0 ? $", and {AssetCount} branding files" : "") + $") from {database}. No student records were included.";
}

public sealed record SetupRestoreResult(string TargetDatabase, IReadOnlyList<string> RestoredLists, int ItemCount, int TeacherCount,
    int AssetCount, IReadOnlyList<string> RejectedLists, IReadOnlyList<string> RejectedAssets, string? TablesMessage)
{
    public string Summary
    {
        get
        {
            var s = $"Restored {RestoredLists.Count} setup lists ({ItemCount} items, including {TeacherCount} teachers" +
                    (AssetCount > 0 ? $", and {AssetCount} branding files" : "") + $") into {TargetDatabase}.";
            if (RejectedLists.Count > 0)
                s += $"\n\nSkipped {RejectedLists.Count} list(s) that are not setup lists (never restored): {string.Join(", ", RejectedLists)}.";
            if (RejectedAssets.Count > 0)
                s += $"\n\nSkipped {RejectedAssets.Count} file(s) that are not branding files: {string.Join(", ", RejectedAssets)}.";
            s += "\n\nNo student records were copied. Close and reopen Settings (and the main window) to see the restored setup.";
            return s;
        }
    }
}

/// <summary>
/// 19 Dec 2026 (Frank: "if I made a new db ... could it set it all up including the teachers and settings"):
/// Backup Setup / Restore Setup / Copy Setup from another database for VU Student Reporting V4.
/// Only the explicit setup allow-list below is ever read or written. Student, employer, attendance, unit result,
/// progress, report, import and Authority to Sit data is never included. Passwords are copied only as their stored
/// PBKDF2 hashes (SAR_AccessPasswords).
/// </summary>
public static class V4SetupBackupService
{
    public const int SchemaVersion = 1;
    public const string FormatName = "VU Student Reporting V4 setup backup";

    public const string Settings = "SAR_Settings";
    public const string EmailSettings = "SAR_EmailSettings";
    public const string EmailTemplates = "SAR_EmailTemplates";
    public const string Qualifications = "SAR_Qualifications";
    public const string Uee30820Units = "SAR_UEE30820units";
    public const string AccessPasswords = "SAR_AccessPasswords";
    public const string TeacherList = "SAR_TeacherList";
    public const string Owners = "SAR_Owners";

    /// <summary>The ONLY lists that Backup / Restore / Copy Setup read or write.</summary>
    public static readonly IReadOnlyList<string> SetupLists =
    [
        Settings,          // LEA / profiling thresholds, LEA folder name, signature mode
        EmailSettings,     // routing addresses and CC lists
        EmailTemplates,    // email templates, Authority to Sit emails, Profiling Correspondence and Profiling Units
        Qualifications,    // qualifications and their units / Authority to Sit rules
        Uee30820Units,     // UEE30820 unit catalogue
        AccessPasswords,   // named access passwords (PBKDF2-SHA256 hashes only)
        TeacherList,       // V4 teachers and Authorised Teacher ticks (Hub Cert III teachers merged in on export)
        Owners,            // Owner allow-list
    ];

    /// <summary>Lists that hold student / employer / report data. Listed so tests can prove none is ever backed up.</summary>
    public static readonly IReadOnlyList<string> StudentDataLists =
    [
        "SAR_AgreementsDetails", "SAR_StudentLogs", "SAR_StudentUnitsDatabase", "SAR_Updates", "SAR_StudentEmploymentStatus",
        "SAR_ElectricalResit", "SAR_ExemplarProfilingStudentDB", "SAR_StudentUnitFlags", "SAR_ProgressHistory",
        "Hub Profiling Attention", "SAR_Imports", "SAR_LeaForms",
    ];

    public static bool IsSetupList(string? name) =>
        SetupLists.Any(s => string.Equals(s, (name ?? "").Trim(), StringComparison.OrdinalIgnoreCase));

    /// <summary>Branding files kept in SAR_Assets: custom VU logo, signature image, imported Outlook signature.</summary>
    public static bool IsBrandingAsset(string? fileName)
    {
        var n = Path.GetFileName(fileName ?? "");
        if (n.Length == 0 || n.Contains('/')) return false;
        return n.StartsWith(SharePointSchema.LogoFilePrefix + ".", StringComparison.OrdinalIgnoreCase)
            || n.StartsWith(SharePointSchema.SignatureFilePrefix + ".", StringComparison.OrdinalIgnoreCase)
            || string.Equals(n, EmailSignature.HtmlFileName, StringComparison.OrdinalIgnoreCase);
    }

    public static string DefaultBackupFileName(DateTime? today = null) =>
        "VUSR-V4-Setup-Backup-" + (today ?? DateTime.Today).ToString("yyyyMMdd", CultureInfo.InvariantCulture) + ".json";

    // ---------------------------------------------------------------- guardrails

    public static string? TargetProblem(string? database)
    {
        var db = (database ?? "").Trim();
        if (db.Length == 0) return "No target database is configured.";
        if (V4SqlSettings.IsBlockedV32Database(db))
            return $"Database '{V4SqlSettings.BlockedV32Database}' is V3.2's live database and is blocked in V4. Nothing was changed.";
        return null;
    }

    public static string? CopyProblem(string? sourceDatabase, string? targetDatabase)
    {
        var src = (sourceDatabase ?? "").Trim();
        var dst = (targetDatabase ?? "").Trim();
        if (src.Length == 0) return "Enter the database to copy the setup from.";
        if (V4SqlSettings.IsBlockedV32Database(src))
            return $"Database '{V4SqlSettings.BlockedV32Database}' is V3.2's live database and is blocked in V4. Nothing was read or changed.";
        if (TargetProblem(dst) is { } t) return t;
        if (string.Equals(src, dst, StringComparison.OrdinalIgnoreCase))
            return $"The source and target database are both '{dst}'. Choose a different source database. Nothing was changed.";
        return null;
    }

    // ---------------------------------------------------------------- teachers

    static readonly string[] TeacherDropFields = ["ID", HubTeachers.SourceField, HubTeachers.HubIdField, "Hub_Highest_Certificate_Taught"];

    /// <summary>
    /// Flattens the Hub Cert III teachers and V4's own SAR_TeacherList rows into clean standalone teacher rows, so a brand-new
    /// database without dbo.HubItems shows the same teachers and Authorised Teacher ticks. Removed teachers are left out, except
    /// that a Hub teacher removed in V4 keeps a hidden "removed" marker row (without its Hub id) so it also stays hidden when the
    /// setup is restored into a database that does have dbo.HubItems.
    /// </summary>
    public static List<Dictionary<string, object?>> FlattenTeachers(
        IReadOnlyList<IReadOnlyDictionary<string, object?>> hub, IReadOnlyList<IReadOnlyDictionary<string, object?>> v4)
    {
        var rows = new List<Dictionary<string, object?>>();
        foreach (var m in HubTeachers.Merge(hub, v4))
        {
            if (HubTeachers.IsRemoved(m)) continue;
            var row = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
            foreach (var (k, v) in m)
                if (!TeacherDropFields.Contains(k, StringComparer.OrdinalIgnoreCase) && !k.StartsWith("@odata", StringComparison.OrdinalIgnoreCase))
                    row[k] = Clean(v);
            var name = HubTeachers.NameOf(m);
            row["Title"] = name;
            row["Teacher_Full_Name"] = name;
            if (HubTeachers.Text(m, "Highest_Certificate_Taught").Length == 0) row["Highest_Certificate_Taught"] = HubTeachers.CertIII;
            row[HubTeachers.AuthorisedField] = HubTeachers.AuthorisedValue(HubTeachers.IsAuthorisedTeacher(m));
            row.Remove(HubTeachers.RemovedField);
            rows.Add(row);
        }

        // hidden removal markers for Hub teachers removed in V4
        foreach (var v in v4)
        {
            if (!HubTeachers.IsRemoved(v)) continue;
            var name = HubTeachers.NameOf(v);
            var e = HubTeachers.Text(v, "E_Number");
            var hid = HubTeachers.Text(v, HubTeachers.HubIdField);
            _ = hid;   // removal markers are kept for every removed teacher, so a backup of a restored database is identical
            // if the teacher is visible again (re-added), do not hide it
            if (rows.Any(r => (e.Length > 0 && string.Equals(HubTeachers.Text(r, "E_Number"), e, StringComparison.OrdinalIgnoreCase)) ||
                              (name.Length > 0 && string.Equals(HubTeachers.NameOf(r), name, StringComparison.OrdinalIgnoreCase)))) continue;
            if (name.Length == 0 && e.Length == 0) continue;
            rows.Add(new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
            {
                ["Title"] = name,
                ["Teacher_Full_Name"] = name,
                ["E_Number"] = e,
                [HubTeachers.RemovedField] = "1",
            });
        }
        return rows;
    }

    public static int CountTeachers(IEnumerable<IReadOnlyDictionary<string, object?>> rows) =>
        rows.Count(r => !HubTeachers.IsRemoved(r) && HubTeachers.NameOf(r).Length > 0);

    static object? Clean(object? v) => v switch
    {
        null => null,
        JsonElement je => je.ValueKind switch
        {
            JsonValueKind.Null or JsonValueKind.Undefined => null,
            JsonValueKind.String => je.GetString(),
            JsonValueKind.True => true,
            JsonValueKind.False => false,
            JsonValueKind.Number when je.TryGetInt64(out var l) => l,
            JsonValueKind.Number => je.GetDouble(),
            _ => je.ToString(),
        },
        string or bool or long or int or double or decimal or float or DateTime or DateTimeOffset => v,
        _ => v.ToString(),
    };

    static Dictionary<string, object?> CleanRow(IReadOnlyDictionary<string, object?> r)
    {
        var d = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        foreach (var (k, v) in r)
            if (!string.Equals(k, "ID", StringComparison.OrdinalIgnoreCase) && !k.StartsWith("@odata", StringComparison.OrdinalIgnoreCase))
                d[k] = Clean(v);
        return d;
    }

    // ---------------------------------------------------------------- export

    /// <summary>Reads the setup lists (read only) from <paramref name="store"/> and returns the backup JSON.</summary>
    public static async Task<SetupExportResult> ExportSetupAsync(ISiteStore store, string sourceDatabase,
        Func<CancellationToken, Task<IReadOnlyList<IReadOnlyDictionary<string, object?>>>>? hubTeachers = null,
        CancellationToken ct = default)
    {
        store = Unwrap(store);
        var existing = await store.GetExistingTitlesAsync(ct).ConfigureAwait(false);
        bool Has(string t) => existing.Any(x => string.Equals(x, t, StringComparison.OrdinalIgnoreCase));

        var lists = new JsonArray();
        int items = 0, teachers = 0, listCount = 0;
        foreach (var name in SetupLists)
        {
            var isTeachers = string.Equals(name, TeacherList, StringComparison.OrdinalIgnoreCase);
            if (!Has(name) && !isTeachers) continue;
            var rows = Has(name) ? await store.GetItemsAsync(name, ct).ConfigureAwait(false) : [];
            List<Dictionary<string, object?>> clean;
            if (isTeachers)
            {
                IReadOnlyList<IReadOnlyDictionary<string, object?>> hub = [];
                if (hubTeachers is not null)
                {
                    try { hub = await hubTeachers(ct).ConfigureAwait(false); }
                    catch (OperationCanceledException) { throw; }
                    catch { hub = []; }
                }
                if (!Has(name) && hub.Count == 0) continue;
                clean = FlattenTeachers(hub, rows);
                teachers = CountTeachers(clean.Select(r => (IReadOnlyDictionary<string, object?>)r));
            }
            else clean = rows.Select(CleanRow).ToList();

            var arr = new JsonArray();
            foreach (var r in clean) arr.Add(JsonSerializer.SerializeToNode(r));
            lists.Add(new JsonObject { ["name"] = name, ["items"] = arr });
            items += clean.Count;
            listCount++;
        }

        var assets = new JsonArray();
        int assetCount = 0;
        if (Has(SharePointSchema.AssetsLibrary) && store is ILibraryFileSource files)
        {
            foreach (var e in await files.ListLibraryAsync(SharePointSchema.AssetsLibrary, ct).ConfigureAwait(false))
            {
                if (e.IsFolder || e.Path.Contains('/') || !IsBrandingAsset(e.Path)) continue;
                var f = await files.ReadLibraryPathAsync(SharePointSchema.AssetsLibrary, e.Path, ct).ConfigureAwait(false);
                if (f is null) continue;
                assets.Add(new JsonObject { ["fileName"] = e.Path, ["contentBase64"] = Convert.ToBase64String(f.Content) });
                assetCount++;
            }
        }

        var doc = new JsonObject
        {
            ["format"] = FormatName,
            ["schemaVersion"] = SchemaVersion,
            ["appVersion"] = AppVersion.Number,
            ["exportedUtc"] = DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture),
            ["sourceDatabase"] = sourceDatabase,
            ["lists"] = lists,
            ["assets"] = assets,
        };
        return new SetupExportResult(doc.ToJsonString(new JsonSerializerOptions { WriteIndented = true }), listCount, items, teachers, assetCount);
    }

    // ---------------------------------------------------------------- parse

    public static SetupBackupDocument Parse(string json)
    {
        JsonNode? root;
        try { root = JsonNode.Parse(json); }
        catch (JsonException ex) { throw new InvalidOperationException("This file is not a valid setup backup (it is not JSON): " + ex.Message); }
        if (root is not JsonObject o) throw new InvalidOperationException("This file is not a valid setup backup.");
        var version = o["schemaVersion"] is JsonValue sv && sv.TryGetValue<int>(out var v) ? v : 0;
        if (version != SchemaVersion)
            throw new InvalidOperationException($"This file is not a VU Student Reporting V4 setup backup (schemaVersion {version}).");
        if (o["lists"] is not JsonArray listsArr)
            throw new InvalidOperationException("This file is not a VU Student Reporting V4 setup backup (no lists).");

        var doc = new SetupBackupDocument
        {
            SchemaVersion = version,
            ExportedUtc = o["exportedUtc"]?.ToString() ?? "",
            SourceDatabase = o["sourceDatabase"]?.ToString() ?? "",
        };
        foreach (var node in listsArr)
        {
            if (node is not JsonObject lo) continue;
            var name = lo["name"]?.ToString()?.Trim() ?? "";
            if (name.Length == 0) continue;
            if (!IsSetupList(name)) { doc.RejectedLists.Add(name); continue; }
            var canonical = SetupLists.First(s => string.Equals(s, name, StringComparison.OrdinalIgnoreCase));
            if (doc.Lists.Any(l => l.Name == canonical)) continue;
            var list = new SetupBackupList { Name = canonical };
            if (lo["items"] is JsonArray items)
                foreach (var it in items)
                    if (it is JsonObject io)
                    {
                        var row = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
                        foreach (var (k, val) in io)
                        {
                            if (string.Equals(k, "ID", StringComparison.OrdinalIgnoreCase) || k.StartsWith("@odata", StringComparison.OrdinalIgnoreCase)) continue;
                            row[k] = val is null ? null : Clean(JsonSerializer.SerializeToElement(val));
                        }
                        list.Items.Add(row);
                    }
            doc.Lists.Add(list);
        }
        if (o["assets"] is JsonArray assetsArr)
            foreach (var node in assetsArr)
            {
                if (node is not JsonObject ao) continue;
                var fn = Path.GetFileName(ao["fileName"]?.ToString() ?? "");
                var b64 = ao["contentBase64"]?.ToString() ?? "";
                if (!IsBrandingAsset(fn)) { if (fn.Length > 0) doc.RejectedAssets.Add(fn); continue; }
                try { Convert.FromBase64String(b64); } catch (FormatException) { doc.RejectedAssets.Add(fn); continue; }
                doc.Assets.Add(new SetupBackupAsset { FileName = fn, ContentBase64 = b64 });
            }
        if (doc.Lists.Count == 0)
            throw new InvalidOperationException("This setup backup contains no setup lists that V4 can restore.");
        return doc;
    }

    // ---------------------------------------------------------------- restore

    /// <summary>
    /// Restores a setup backup into <paramref name="targetDatabase"/>. Creates missing Sr* tables first, then replaces the rows of
    /// each setup list in the file inside one transaction. Lists not in the file, and all student data, are left as they are.
    /// </summary>
    public static async Task<SetupRestoreResult> RestoreSetupAsync(ISiteStore store, string targetDatabase, string json,
        Func<CancellationToken, Task<string>>? ensureTables = null, CancellationToken ct = default)
    {
        if (TargetProblem(targetDatabase) is { } bad) throw new InvalidOperationException(bad);
        var doc = Parse(json);
        store = Unwrap(store);
        string? tables = null;
        if (ensureTables is not null) tables = await ensureTables(ct).ConfigureAwait(false);

        async Task Work(CancellationToken token)
        {
            foreach (var list in doc.Lists)
            {
                if (!IsSetupList(list.Name)) continue;   // belt and braces
                if (!await store.ExistsAsync(list.Name, token).ConfigureAwait(false))
                {
                    var def = SharePointSchema.FindList(list.Name) ?? new ListDefinition(list.Name, "VU Student Reporting V4 setup", []);
                    try { await store.CreateListAsync(def, token).ConfigureAwait(false); }
                    catch (InvalidOperationException) { if (!await store.ExistsAsync(list.Name, token).ConfigureAwait(false)) throw; }
                }
                var current = await store.GetItemsAsync(list.Name, token).ConfigureAwait(false);
                var ids = current.Select(r => r.TryGetValue("ID", out var id) ? id : null).Where(id => id is not null).Select(id => id!).ToList();
                if (ids.Count > 0) await store.DeleteItemsAsync(list.Name, ids, token).ConfigureAwait(false);
                if (list.Items.Count > 0)
                    await store.AddItemsAsync(list.Name, list.Items.Select(i => (IReadOnlyDictionary<string, object?>)i).ToList(), token).ConfigureAwait(false);
            }

            if (doc.Assets.Count > 0)
            {
                if (!await store.ExistsAsync(SharePointSchema.AssetsLibrary, token).ConfigureAwait(false))
                {
                    var lib = SharePointSchema.Libraries.First(l => l.Title == SharePointSchema.AssetsLibrary);
                    try { await store.CreateLibraryAsync(lib, token).ConfigureAwait(false); }
                    catch (InvalidOperationException) { if (!await store.ExistsAsync(SharePointSchema.AssetsLibrary, token).ConfigureAwait(false)) throw; }
                }
                foreach (var a in doc.Assets)
                    await store.SaveLibraryFileAsync(SharePointSchema.AssetsLibrary, a.FileName, Convert.FromBase64String(a.ContentBase64), token).ConfigureAwait(false);
            }
        }

        if (store is IAtomicListSync atomic) await atomic.ExecuteSyncTransactionAsync(Work, ct).ConfigureAwait(false);
        else await Work(ct).ConfigureAwait(false);

        var teacherList = doc.Lists.FirstOrDefault(l => l.Name == TeacherList);
        var teachers = teacherList is null ? 0 : CountTeachers(teacherList.Items.Select(r => (IReadOnlyDictionary<string, object?>)r));
        return new SetupRestoreResult(targetDatabase, doc.Lists.Select(l => l.Name).ToList(), doc.Lists.Sum(l => l.Items.Count), teachers,
            doc.Assets.Count, doc.RejectedLists, doc.RejectedAssets, tables);
    }

    // ---------------------------------------------------------------- copy between databases

    /// <summary>Copies the setup from <paramref name="sourceDatabase"/> (read only) into the configured target database on the same SQL Server.</summary>
    public static async Task<SetupRestoreResult> CopySetupFromDatabaseAsync(V4SqlSettings target, string? password, string sourceDatabase,
        CancellationToken ct = default)
    {
        var src = (sourceDatabase ?? "").Trim();
        if (CopyProblem(src, target.Database) is { } bad) throw new InvalidOperationException(bad);
        if (target.Validate() is { } invalid) throw new InvalidOperationException(invalid);

        var source = target with { Database = src };
        var sourceStore = new SqlServerSiteStore(source, () => password);
        SetupExportResult export;
        try
        {
            export = await ExportSetupAsync(sourceStore, src,
                async c => HubTeachers.ParseAll(await HubTeachers.ReadJsonAsync(source, () => password, c).ConfigureAwait(false)), ct).ConfigureAwait(false);
        }
        catch (SqlServerNotSetUpException)
        {
            throw new InvalidOperationException($"'{src}' does not have the Student Reporting tables (SrLists, SrItems). Nothing was changed.");
        }

        var targetStore = new SqlServerSiteStore(target, () => password);
        var result = await RestoreSetupAsync(targetStore, target.Database, export.Json,
            c => SrSqlDiagnostics.EnsureStudentReportingTablesAsync(target, password, c), ct).ConfigureAwait(false);
        return result;
    }

    /// <summary>Backup / restore against the configured SQL database.</summary>
    public static Task<SetupExportResult> ExportFromSqlAsync(V4SqlSettings settings, string? password, CancellationToken ct = default)
    {
        if (TargetProblem(settings.Database) is { } bad) throw new InvalidOperationException(bad);
        return ExportSetupAsync(new SqlServerSiteStore(settings, () => password), settings.Database,
            async c => HubTeachers.ParseAll(await HubTeachers.ReadJsonAsync(settings, () => password, c).ConfigureAwait(false)), ct);
    }

    public static Task<SetupRestoreResult> RestoreToSqlAsync(V4SqlSettings settings, string? password, string json, CancellationToken ct = default) =>
        RestoreSetupAsync(new SqlServerSiteStore(settings, () => password), settings.Database, json,
            c => SrSqlDiagnostics.EnsureStudentReportingTablesAsync(settings, password, c), ct);

    static ISiteStore Unwrap(ISiteStore store)
    {
        while (store is IWrapsSiteStore w) store = w.Inner;
        return store;
    }
}
