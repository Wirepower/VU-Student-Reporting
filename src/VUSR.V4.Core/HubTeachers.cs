using System.Text.Json;
using Microsoft.Data.SqlClient;

namespace VUSR.SharePoint.Core;

/// <summary>V4 update (19 Dec 2026, Frank: "Can we pre-populate all the Cert III teachers in here too"): the Cert III teachers kept by
/// Electrotechnology Hub in dbo.HubItems (EntityType 'Teacher'), read only, mapped to SAR_TeacherList rows with the same rules as the Hub's
/// StudentReportingTeachers.Rows. Nothing here writes to dbo.HubItems.</summary>
public static class HubTeachers
{
    public const string HubIdPrefix = "hub:";
    /// <summary>On a V4 SAR_TeacherList row: the Hub teacher it edits or removes.</summary>
    public const string HubIdField = "HubTeacherId";
    /// <summary>On a V4 SAR_TeacherList row: "1" when the Hub teacher was removed in Settings › Teachers (hidden everywhere).</summary>
    public const string RemovedField = "V4_Removed";
    /// <summary>Shown in Settings › Teachers: where the row comes from.</summary>
    public const string SourceField = "V4_Source";
    public const string SourceHub = "Hub";
    public const string SourceHubEdited = "Hub (edited in V4)";
    public const string SourceV4 = "Added in V4";
    public const string CertIII = "Certificate III";
    /// <summary>19 Dec 2026 (Frank: "add a checkbox for this to enable an authorised teacher"): "1" when the teacher may be picked as the
    /// Authorized Teacher on Authority to Sit letters. Saved only in V4's own SAR_TeacherList rows. Missing or anything else = not authorised.</summary>
    public const string AuthorisedField = "Authorised_Teacher";

    public static bool IsAuthorisedTeacher(IReadOnlyDictionary<string, object?> row) =>
        Text(row, AuthorisedField) is "1" or "True" or "true" or "Yes" or "yes";

    public static string AuthorisedValue(bool authorised) => authorised ? "1" : "0";

    /// <summary>The Authorized Teacher signers: only teachers ticked Authorised Teacher, by name. Never the signed-in login name.</summary>
    public static IReadOnlyList<AtsSigner> AuthorisedSigners(IEnumerable<IReadOnlyDictionary<string, object?>> rows)
    {
        var list = new List<AtsSigner>();
        foreach (var r in rows)
        {
            if (!IsAuthorisedTeacher(r) || IsRemoved(r)) continue;
            var name = NameOf(r);
            if (name.Length == 0 || list.Any(x => string.Equals(x.Name, name, StringComparison.OrdinalIgnoreCase))) continue;
            var email = Text(r, "Email");
            list.Add(new AtsSigner(email.Length == 0 ? "teacher:" + name : email, name, email));
        }
        return list.OrderBy(s => s.Name, StringComparer.OrdinalIgnoreCase).ToList();
    }
    public const string ReadSql = "SELECT Id, Json FROM dbo.HubItems WHERE EntityType = 'Teacher' AND IsDeleted = 0";

    /// <summary>Reads the Hub teacher JSON documents (read only). A missing dbo.HubItems table, or any read problem, gives an empty list.</summary>
    public static async Task<IReadOnlyList<(string Id, string Json)>> ReadJsonAsync(V4SqlSettings settings, Func<string?>? password = null, CancellationToken ct = default)
    {
        try
        {
            var list = new List<(string, string)>();
            await using var c = new SqlConnection(settings.ConnectionString(password?.Invoke()));
            await c.OpenAsync(ct).ConfigureAwait(false);
            await using var cmd = new SqlCommand(ReadSql, c) { CommandTimeout = 60 };
            await using var r = await cmd.ExecuteReaderAsync(ct).ConfigureAwait(false);
            while (await r.ReadAsync(ct).ConfigureAwait(false))
                if (!r.IsDBNull(1)) list.Add((r.GetValue(0)?.ToString() ?? "", r.GetString(1)));
            return list;
        }
        catch (OperationCanceledException) { throw; }
        catch { return []; }   // no dbo.HubItems, no permission, or SQL not reachable: V4's own teacher list is used
    }

    static bool TryProp(JsonElement o, string name, out JsonElement v)
    {
        foreach (var p in o.EnumerateObject())
            if (string.Equals(p.Name, name, StringComparison.OrdinalIgnoreCase)) { v = p.Value; return true; }
        v = default;
        return false;
    }

    static string Str(JsonElement o, string name) =>
        TryProp(o, name, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString()?.Trim() ?? "" : "";

    /// <summary>True when the property is missing, null or not false (the Hub default for isActive and certIII).</summary>
    static bool NotFalse(JsonElement o, string name) => !(TryProp(o, name, out var v) && v.ValueKind == JsonValueKind.False);
    static bool IsTrue(JsonElement o, string name) => TryProp(o, name, out var v) && v.ValueKind == JsonValueKind.True;

    /// <summary>One Hub teacher JSON document as a SAR_TeacherList row, or null when it is not an active, not deleted, not LND Cert III teacher.</summary>
    public static IReadOnlyDictionary<string, object?>? ParseTeacher(string id, string json)
    {
        try
        {
            using var doc = JsonDocument.Parse(json);
            var o = doc.RootElement;
            if (o.ValueKind != JsonValueKind.Object) return null;
            if (!NotFalse(o, "isActive") || IsTrue(o, "isDeleted") || IsTrue(o, "isLnd")) return null;
            var name = Str(o, "name");
            if (name.Length == 0) return null;
            var certIII = NotFalse(o, "certIII");
            var certII = IsTrue(o, "certII");
            var declared = Str(o, "highestCertificateTaught");
            var highest = declared.Length > 0 ? declared : certIII ? CertIII : certII ? "Certificate II" : "";
            // Cert III teachers: the Hub's Cert III tick (default on), or a highest certificate of Certificate III.
            if (!certIII && !string.Equals(highest, CertIII, StringComparison.OrdinalIgnoreCase)) return null;
            var email = Str(o, "email");
            var upn = Str(o, "upn");
            if (email.Length == 0 && upn.Contains('@')) email = upn;
            var hubId = Str(o, "id");
            if (hubId.Length == 0) hubId = id;
            return new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
            {
                ["ID"] = HubIdPrefix + hubId,
                [HubIdField] = hubId,
                ["Title"] = name,
                ["Teacher_Full_Name"] = name,
                ["E_Number"] = Str(o, "eNumber"),
                ["Email"] = email,
                ["Contact_Number"] = Str(o, "contactNumber"),
                ["Teams_Phone_Number"] = Str(o, "vuTeamsPhoneNumber"),
                ["Department"] = Str(o, "department"),
                ["Highest_Certificate_Taught"] = CertIII,
                ["Hub_Highest_Certificate_Taught"] = highest,
                ["Position"] = Str(o, "position"),
                [SourceField] = SourceHub,
            };
        }
        catch (JsonException) { return null; }
    }

    public static IReadOnlyList<IReadOnlyDictionary<string, object?>> ParseAll(IEnumerable<(string Id, string Json)> docs) =>
        docs.Select(d => ParseTeacher(d.Id, d.Json)).OfType<IReadOnlyDictionary<string, object?>>()
            .OrderBy(r => Text(r, "Teacher_Full_Name"), StringComparer.OrdinalIgnoreCase).ToList();

    public static string Text(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var v) && v is not null ? v.ToString()?.Trim() ?? "" : "";

    /// <summary>The teacher's name: Teacher_Full_Name, or Title when that is blank (older V4 rows only saved Title).</summary>
    public static string NameOf(IReadOnlyDictionary<string, object?> row)
    {
        var n = Text(row, "Teacher_Full_Name");
        return n.Length > 0 ? n : Text(row, "Title");
    }

    static string Norm(string s) => string.Join(" ", s.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)).ToUpperInvariant();

    public static bool IsRemoved(IReadOnlyDictionary<string, object?> row) => Text(row, RemovedField) is "1" or "True" or "true";

    public static bool IsHubId(object? id) => (id?.ToString() ?? "").StartsWith(HubIdPrefix, StringComparison.OrdinalIgnoreCase);

    /// <summary>The fields a new V4 teacher row gets (Add teacher).</summary>
    public static Dictionary<string, object?> NewTeacherFields(string name, string email) => new(StringComparer.OrdinalIgnoreCase)
    {
        ["Title"] = name.Trim(),
        ["Teacher_Full_Name"] = name.Trim(),
        ["Email"] = email.Trim(),
        ["Highest_Certificate_Taught"] = CertIII,
    };

    /// <summary>Hub Cert III teachers as the base list, merged with V4's own SAR_TeacherList rows. A V4 row matches a Hub teacher by the saved
    /// Hub teacher id, else by E-number, else by name; the V4 row wins. A V4 row marked removed hides its Hub teacher.</summary>
    public static IReadOnlyList<IReadOnlyDictionary<string, object?>> Merge(
        IReadOnlyList<IReadOnlyDictionary<string, object?>> hub, IReadOnlyList<IReadOnlyDictionary<string, object?>> v4)
    {
        var result = new List<Dictionary<string, object?>>();
        var byHubId = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var byE = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var byName = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (var h in hub)
        {
            var copy = new Dictionary<string, object?>(h, StringComparer.OrdinalIgnoreCase) { [SourceField] = SourceHub };
            var i = result.Count;
            result.Add(copy);
            var hid = Text(h, HubIdField);
            if (hid.Length > 0) byHubId.TryAdd(hid, i);
            var e = Norm(Text(h, "E_Number"));
            if (e.Length > 0) byE.TryAdd(e, i);
            var n = Norm(NameOf(h));
            if (n.Length > 0) byName.TryAdd(n, i);
        }
        var used = new HashSet<int>();
        foreach (var v in v4)
        {
            int? match = null;
            var hid = Text(v, HubIdField);
            if (hid.Length > 0 && byHubId.TryGetValue(hid, out var a)) match = a;
            if (match is null) { var e = Norm(Text(v, "E_Number")); if (e.Length > 0 && byE.TryGetValue(e, out var b)) match = b; }
            if (match is null) { var n = Norm(NameOf(v)); if (n.Length > 0 && byName.TryGetValue(n, out var c)) match = c; }
            if (match is { } m && used.Contains(m)) match = null;

            if (match is { } idx)
            {
                used.Add(idx);
                if (IsRemoved(v)) { result[idx] = null!; continue; }
                var hubRow = result[idx];
                var merged = new Dictionary<string, object?>(hubRow, StringComparer.OrdinalIgnoreCase);
                foreach (var (k, val) in v)
                {
                    if (string.Equals(k, "ID", StringComparison.OrdinalIgnoreCase)) continue;
                    if (val is null || (val is string s && s.Trim().Length == 0)) continue;   // blank V4 fields keep the Hub value
                    merged[k] = val;
                }
                var name = NameOf(v);
                if (name.Length == 0) name = NameOf(hubRow);
                merged["Title"] = name;
                merged["Teacher_Full_Name"] = name;
                if (Text(merged, "Highest_Certificate_Taught").Length == 0) merged["Highest_Certificate_Taught"] = CertIII;
                merged["ID"] = Text(v, "ID");
                merged[HubIdField] = Text(hubRow, HubIdField);
                merged[SourceField] = SourceHubEdited;
                result[idx] = merged;
            }
            else
            {
                if (IsRemoved(v)) continue;
                var copy = new Dictionary<string, object?>(v, StringComparer.OrdinalIgnoreCase);
                var name = NameOf(v);
                copy["Title"] = name;
                copy["Teacher_Full_Name"] = name;
                if (Text(copy, "Highest_Certificate_Taught").Length == 0) copy["Highest_Certificate_Taught"] = CertIII;
                copy[SourceField] = SourceV4;
                result.Add(copy);
            }
        }
        return result.Where(r => r is not null && NameOf(r).Length > 0)
            .OrderBy(r => NameOf(r), StringComparer.OrdinalIgnoreCase)
            .Select(r => (IReadOnlyDictionary<string, object?>)r).ToList();
    }
}

/// <summary>V4 update (19 Dec 2026): SAR_TeacherList reads return the Hub Cert III teachers merged with V4's own rows. Writes only ever go to
/// V4's SAR_TeacherList rows in dbo.SrItems, never to dbo.HubItems. Editing or removing a Hub teacher saves a V4 row for that teacher.</summary>
public sealed class HubTeachersSiteStore(ISiteStore inner, Func<CancellationToken, Task<IReadOnlyList<IReadOnlyDictionary<string, object?>>>> hubTeachers)
    : ISiteStore, IWrapsSiteStore
{
    public ISiteStore Inner => inner;

    static bool IsTeachers(string title) => string.Equals(title, SharePointSchema.TeacherList, StringComparison.OrdinalIgnoreCase);

    async Task<IReadOnlyList<IReadOnlyDictionary<string, object?>>> RawV4Async(CancellationToken ct)
    {
        try { return await inner.GetItemsAsync(SharePointSchema.TeacherList, ct).ConfigureAwait(false); }
        catch (SqlServerNotSetUpException) { return []; }
    }

    async Task<IReadOnlyList<IReadOnlyDictionary<string, object?>>> HubAsync(CancellationToken ct)
    {
        try { return await hubTeachers(ct).ConfigureAwait(false); }
        catch (OperationCanceledException) { throw; }
        catch { return []; }
    }

    public async Task<IReadOnlyList<string>> GetExistingTitlesAsync(CancellationToken cancellationToken = default)
    {
        var t = (await inner.GetExistingTitlesAsync(cancellationToken).ConfigureAwait(false)).ToList();
        if (!t.Any(x => IsTeachers(x))) t.Add(SharePointSchema.TeacherList);
        return t;
    }

    public async Task<bool> ExistsAsync(string title, CancellationToken cancellationToken = default) =>
        IsTeachers(title) || await inner.ExistsAsync(title, cancellationToken).ConfigureAwait(false);

    public Task CreateListAsync(ListDefinition definition, CancellationToken cancellationToken = default) => inner.CreateListAsync(definition, cancellationToken);
    public Task CreateLibraryAsync(LibraryDefinition definition, CancellationToken cancellationToken = default) => inner.CreateLibraryAsync(definition, cancellationToken);
    public Task SeedItemsAsync(string listTitle, IReadOnlyList<SeedItem> items, CancellationToken cancellationToken = default) => inner.SeedItemsAsync(listTitle, items, cancellationToken);

    public async Task<IReadOnlyList<IReadOnlyDictionary<string, object?>>> GetItemsAsync(string listTitle, CancellationToken cancellationToken = default)
    {
        if (!IsTeachers(listTitle)) return await inner.GetItemsAsync(listTitle, cancellationToken).ConfigureAwait(false);
        return HubTeachers.Merge(await HubAsync(cancellationToken).ConfigureAwait(false), await RawV4Async(cancellationToken).ConfigureAwait(false));
    }

    public Task<StoredList?> GetListAsync(string title, CancellationToken cancellationToken = default) => inner.GetListAsync(title, cancellationToken);

    async Task EnsureTeacherListAsync(CancellationToken ct)
    {
        if (await inner.ExistsAsync(SharePointSchema.TeacherList, ct).ConfigureAwait(false)) return;
        var def = SharePointSchema.FindList(SharePointSchema.TeacherList);
        try { await inner.CreateListAsync(def ?? new ListDefinition(SharePointSchema.TeacherList, "Teachers", []), ct).ConfigureAwait(false); }
        catch (InvalidOperationException) { /* created meanwhile */ }
    }

    static Dictionary<string, object?> Normalized(IReadOnlyDictionary<string, object?> fields)
    {
        var d = new Dictionary<string, object?>(fields, StringComparer.OrdinalIgnoreCase);
        var name = HubTeachers.NameOf(d);
        if (name.Length > 0) { d["Title"] = name; d["Teacher_Full_Name"] = name; }
        if (HubTeachers.Text(d, "Highest_Certificate_Taught").Length == 0) d["Highest_Certificate_Taught"] = HubTeachers.CertIII;
        return d;
    }

    public async Task AddItemsAsync(string listTitle, IReadOnlyList<IReadOnlyDictionary<string, object?>> items, CancellationToken cancellationToken = default)
    {
        if (!IsTeachers(listTitle)) { await inner.AddItemsAsync(listTitle, items, cancellationToken).ConfigureAwait(false); return; }
        await EnsureTeacherListAsync(cancellationToken).ConfigureAwait(false);
        await inner.AddItemsAsync(listTitle, items.Select(i => (IReadOnlyDictionary<string, object?>)Normalized(i)).ToList(), cancellationToken).ConfigureAwait(false);
    }

    public Task UpdateItemFieldsAsync(string listTitle, object itemId, IReadOnlyDictionary<string, object?> fields, CancellationToken cancellationToken = default) =>
        UpdateItemsAsync(listTitle, [(itemId, fields)], cancellationToken);

    public async Task UpdateItemsAsync(string listTitle, IReadOnlyList<(object Id, IReadOnlyDictionary<string, object?> Fields)> updates, CancellationToken cancellationToken = default)
    {
        if (!IsTeachers(listTitle)) { await inner.UpdateItemsAsync(listTitle, updates, cancellationToken).ConfigureAwait(false); return; }
        foreach (var (id, fields) in updates)
        {
            var f = Normalized(fields);
            if (HubTeachers.IsHubId(id))
            {
                // a Hub teacher edited in V4: save a V4 row for that Hub teacher (the Hub record is never changed)
                var hubId = id.ToString()![HubTeachers.HubIdPrefix.Length..];
                var hub = (await HubAsync(cancellationToken).ConfigureAwait(false)).FirstOrDefault(h => string.Equals(HubTeachers.Text(h, HubTeachers.HubIdField), hubId, StringComparison.OrdinalIgnoreCase));
                var row = hub is null ? new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase) : new Dictionary<string, object?>(hub, StringComparer.OrdinalIgnoreCase);
                row.Remove("ID"); row.Remove(HubTeachers.SourceField);
                foreach (var (k, v) in f) row[k] = v;
                row[HubTeachers.HubIdField] = hubId;
                row = Normalized(row);
                await EnsureTeacherListAsync(cancellationToken).ConfigureAwait(false);
                await inner.AddItemsAsync(listTitle, [row], cancellationToken).ConfigureAwait(false);
            }
            else
                await inner.UpdateItemsAsync(listTitle, [(id, f)], cancellationToken).ConfigureAwait(false);
        }
    }

    public async Task DeleteItemsAsync(string listTitle, IReadOnlyList<object> itemIds, CancellationToken cancellationToken = default)
    {
        if (!IsTeachers(listTitle)) { await inner.DeleteItemsAsync(listTitle, itemIds, cancellationToken).ConfigureAwait(false); return; }
        var raw = await RawV4Async(cancellationToken).ConfigureAwait(false);
        var hub = await HubAsync(cancellationToken).ConfigureAwait(false);
        foreach (var id in itemIds)
        {
            if (HubTeachers.IsHubId(id))
            {
                var hubId = id.ToString()![HubTeachers.HubIdPrefix.Length..];
                var h = hub.FirstOrDefault(x => string.Equals(HubTeachers.Text(x, HubTeachers.HubIdField), hubId, StringComparison.OrdinalIgnoreCase));
                await AddRemovedAsync(hubId, h, cancellationToken).ConfigureAwait(false);
                continue;
            }
            var key = id?.ToString() ?? "";
            var v = raw.FirstOrDefault(x => HubTeachers.Text(x, "ID") == key);
            await inner.DeleteItemsAsync(listTitle, [id], cancellationToken).ConfigureAwait(false);
            if (v is null) continue;
            // a V4 edit of a Hub teacher: deleting it would bring the Hub teacher back, so keep a "removed" marker for that Hub teacher
            var linked = hub.FirstOrDefault(h => Matches(h, v));
            if (linked is not null) await AddRemovedAsync(HubTeachers.Text(linked, HubTeachers.HubIdField), linked, cancellationToken).ConfigureAwait(false);
        }
    }

    static bool Matches(IReadOnlyDictionary<string, object?> hub, IReadOnlyDictionary<string, object?> v)
    {
        var hid = HubTeachers.Text(v, HubTeachers.HubIdField);
        if (hid.Length > 0) return string.Equals(hid, HubTeachers.Text(hub, HubTeachers.HubIdField), StringComparison.OrdinalIgnoreCase);
        var e = HubTeachers.Text(v, "E_Number");
        if (e.Length > 0 && string.Equals(e, HubTeachers.Text(hub, "E_Number"), StringComparison.OrdinalIgnoreCase)) return true;
        var n = HubTeachers.NameOf(v);
        return n.Length > 0 && string.Equals(n, HubTeachers.NameOf(hub), StringComparison.OrdinalIgnoreCase);
    }

    async Task AddRemovedAsync(string hubId, IReadOnlyDictionary<string, object?>? hub, CancellationToken ct)
    {
        var row = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            [HubTeachers.HubIdField] = hubId,
            [HubTeachers.RemovedField] = "1",
            ["Title"] = hub is null ? "" : HubTeachers.NameOf(hub),
            ["Teacher_Full_Name"] = hub is null ? "" : HubTeachers.NameOf(hub),
            ["E_Number"] = hub is null ? "" : HubTeachers.Text(hub, "E_Number"),
        };
        await EnsureTeacherListAsync(ct).ConfigureAwait(false);
        await inner.AddItemsAsync(SharePointSchema.TeacherList, [row], ct).ConfigureAwait(false);
    }

    public Task SaveLibraryFileAsync(string libraryTitle, string fileName, byte[] content, CancellationToken cancellationToken = default) => inner.SaveLibraryFileAsync(libraryTitle, fileName, content, cancellationToken);
    public Task EnsureLibraryFolderAsync(string libraryTitle, string folderName, CancellationToken cancellationToken = default) => inner.EnsureLibraryFolderAsync(libraryTitle, folderName, cancellationToken);
    public Task SaveLibraryFileInFolderAsync(string libraryTitle, string folderName, string fileName, byte[] content, CancellationToken cancellationToken = default) => inner.SaveLibraryFileInFolderAsync(libraryTitle, folderName, fileName, content, cancellationToken);
    public Task<LibraryFile?> TryReadLibraryFileAsync(string libraryTitle, string fileNameOrPrefix, CancellationToken cancellationToken = default) => inner.TryReadLibraryFileAsync(libraryTitle, fileNameOrPrefix, cancellationToken);
    public Task DeleteLibraryFileAsync(string libraryTitle, string fileName, CancellationToken cancellationToken = default) => inner.DeleteLibraryFileAsync(libraryTitle, fileName, cancellationToken);
}
