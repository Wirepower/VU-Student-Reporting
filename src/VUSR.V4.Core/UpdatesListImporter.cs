namespace VUSR.SharePoint.Core;

/// <summary>
/// Loads V3.2 Updates table dates (StudentDatabaseDate for Teacher Home,
/// DatabaseUpdateDate for Student Units) from a SQL-export Updates.csv.
/// When present next to a monthly import, these dates replace the clock stamp
/// written by the agreements / unit-report importers.
/// </summary>
public static class UpdatesListImporter
{
    public const string FileName = "Updates.csv";

    public static string? FindNearby(string? sourcePath)
    {
        var dirs = new List<string>();
        if (!string.IsNullOrWhiteSpace(sourcePath))
        {
            if (File.Exists(sourcePath) &&
                string.Equals(Path.GetFileName(sourcePath), FileName, StringComparison.OrdinalIgnoreCase))
                return sourcePath;
            var dir = Directory.Exists(sourcePath) ? sourcePath : Path.GetDirectoryName(sourcePath);
            if (!string.IsNullOrWhiteSpace(dir)) dirs.Add(dir);
        }

        try { dirs.Add(AppPaths.TestImportsDirectory); } catch { /* path may be unset in tests */ }

        foreach (var dir in dirs.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            if (string.IsNullOrWhiteSpace(dir) || !Directory.Exists(dir)) continue;
            var candidate = Path.Combine(dir, FileName);
            if (File.Exists(candidate)) return candidate;
        }

        return null;
    }

    public static bool TryRead(string path, out DateTime? studentDatabaseDate, out DateTime? unitsDatabaseDate, out string? versionNumber)
    {
        studentDatabaseDate = null;
        unitsDatabaseDate = null;
        versionNumber = null;
        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) return false;

        var rows = CsvParser.ReadFile(path);
        if (rows.Count < 2) return false;
        var header = rows[0];
        var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < header.Count; i++)
        {
            var name = header[i]?.ToString()?.Trim() ?? "";
            if (name.Length > 0 && !map.ContainsKey(name)) map[name] = i;
        }

        // Prefer the ID=1 row like V3.2, else the first data row.
        IReadOnlyList<object?>? chosen = null;
        for (var r = 1; r < rows.Count; r++)
        {
            var row = rows[r];
            if (Get(row, map, "Id") == "1" || Get(row, map, "ID") == "1")
            {
                chosen = row;
                break;
            }
            chosen ??= row;
        }
        if (chosen is null) return false;

        studentDatabaseDate = AustralianDate.ParseOrNull(Get(chosen, map, "StudentDatabaseDate"));
        unitsDatabaseDate = AustralianDate.ParseOrNull(Get(chosen, map, "DatabaseUpdateDate"));
        var version = Get(chosen, map, "VersionNumber");
        versionNumber = string.IsNullOrWhiteSpace(version) ? null : version;
        return studentDatabaseDate.HasValue || unitsDatabaseDate.HasValue;
    }

    public static async Task<bool> TryApplyNearbyAsync(
        ISiteStore store,
        string? sourcePath,
        IList<string>? log,
        CancellationToken cancellationToken = default)
    {
        var path = FindNearby(sourcePath);
        if (path is null) return false;
        if (!TryRead(path, out var studentDate, out var unitsDate, out var version))
        {
            log?.Add("Updates.csv was found but no StudentDatabaseDate or DatabaseUpdateDate could be read.");
            return false;
        }

        if (!await store.ExistsAsync(SharePointSchema.Updates, cancellationToken).ConfigureAwait(false))
            return false;

        var fields = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        if (studentDate.HasValue) fields["StudentDatabaseDate"] = studentDate.Value;
        if (unitsDate.HasValue) fields["DatabaseUpdateDate"] = unitsDate.Value;
        // 7.0.0: only the database dates are kept (data). The app version is not stored or shown: Electrotechnology Hub updates itself.

        var items = await store.GetItemsAsync(SharePointSchema.Updates, cancellationToken).ConfigureAwait(false);
        if (items.Count == 0)
        {
            fields["Title"] = "Updates";
            await store.AddItemsAsync(SharePointSchema.Updates, new[] { fields }, cancellationToken).ConfigureAwait(false);
        }
        else
        {
            items[0].TryGetValue("ID", out var id);
            await store.UpdateItemFieldsAsync(SharePointSchema.Updates, id ?? 1, fields, cancellationToken).ConfigureAwait(false);
        }

        var au = System.Globalization.CultureInfo.GetCultureInfo("en-AU");
        log?.Add(
            "Updates dates were taken from " + Path.GetFileName(path) +
            " (StudentDatabaseDate " + (studentDate.HasValue ? studentDate.Value.ToString("dd/MM/yyyy", au) : "unchanged") +
            ", DatabaseUpdateDate " + (unitsDate.HasValue ? unitsDate.Value.ToString("dd/MM/yyyy", au) : "unchanged") + ").");
        return true;
    }

    private static string Get(IReadOnlyList<object?> row, IReadOnlyDictionary<string, int> map, string key)
    {
        if (!map.TryGetValue(key, out var index) || index < 0 || index >= row.Count) return "";
        return row[index]?.ToString()?.Trim() ?? "";
    }
}
