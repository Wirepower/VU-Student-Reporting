using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace VUSR.SharePoint.Core;

/// <summary>4.0.0 #51 (Frank 26 Nov 9:45pm): one recorded Unit Report import. Written once. A correction is its own import beside the original.</summary>
public sealed record ProgressImport(Guid ImportId, DateTimeOffset ImportedUtc, string ImportedBy, string FileName, string Label, string ContentSha256,
    int StudentCount, Guid? CorrectionOf = null, string CorrectionReason = "", DateTimeOffset? AgreementsImportedUtc = null);

/// <summary>One unit on one student's record, as the report said it.</summary>
public sealed record ProgressUnit(string Code, string Status, string Grade);

/// <summary>One student in one import. Counts, block group and qualification at that time, and every unit with its status.</summary>
public sealed record ProgressRecord(Guid ImportId, string StudentId, string BlockGroup, string Qualification, int CompletedCount, int CreditedCount,
    IReadOnlyList<ProgressUnit> Units, decimal? CourseHoursCompleted = null);

/// <summary>Where progress history is kept: dbo.SrProgressImports and dbo.SrProgressRecords on SQL Server (schema 4), the SAR_ProgressHistory
/// list on SharePoint, in memory for the SAMPLE and Demo. Write once: no update or delete.</summary>
public interface IProgressHistoryStore
{
    Task<IReadOnlyList<ProgressImport>> ImportsAsync(CancellationToken ct = default);
    Task<IReadOnlyList<ProgressRecord>> RecordsAsync(string? studentId = null, CancellationToken ct = default);
    Task AddAsync(ProgressImport import, IReadOnlyList<ProgressRecord> records, CancellationToken ct = default);
}

public sealed class InMemoryProgressHistoryStore : IProgressHistoryStore
{
    readonly List<ProgressImport> _imports = []; readonly List<ProgressRecord> _records = []; readonly object _gate = new();
    public Task<IReadOnlyList<ProgressImport>> ImportsAsync(CancellationToken ct = default) { lock (_gate) return Task.FromResult<IReadOnlyList<ProgressImport>>(_imports.ToList()); }
    public Task<IReadOnlyList<ProgressRecord>> RecordsAsync(string? studentId = null, CancellationToken ct = default)
    {
        lock (_gate) return Task.FromResult<IReadOnlyList<ProgressRecord>>(_records.Where(r => studentId is null || r.StudentId == StudentId.Normalize(studentId)).ToList());
    }
    public Task AddAsync(ProgressImport import, IReadOnlyList<ProgressRecord> records, CancellationToken ct = default)
    {
        lock (_gate)
        {
            if (import.CorrectionOf is null && _imports.Any(i => i.CorrectionOf is null && i.ContentSha256 == import.ContentSha256))
                throw new InvalidOperationException("That report is already recorded.");   // the same rule as the SQL unique index
            _imports.Add(import); _records.AddRange(records);
        }
        return Task.CompletedTask;
    }
}

/// <summary>The history rules. Pure, so the SQL, SharePoint and SAMPLE stores all behave the same.</summary>
public static class ProgressHistory
{
    public const string ListTitle = "SAR_ProgressHistory";
    public const string NoHistoryYet = "No progress history yet. History starts with the next Unit Report import.";
    public const string NotInYourGroups = "No student with that ID in your block groups.";
    public const string HoursSource = "Course hours come from the Agreements import";
    public const string NotSetUpSql = "Progress history needs SQL schema 4. The database owner can run Set up SQL Server.";
    public static readonly IReadOnlyList<int> Periods = [8, 12, 16];
    /// <summary>Frank 26 Nov 10:09pm: 12 weeks by default (some units run 10 weeks), amber from 12 weeks, red from 16.</summary>
    public const int DefaultPeriodWeeks = 12, AmberWeeks = 12, RedWeeks = 16;

    static string Cell(IReadOnlyDictionary<string, object?> r, string k) => r.TryGetValue(k, out var v) && v is not null ? Convert.ToString(v, CultureInfo.InvariantCulture)?.Trim() ?? "" : "";

    /// <summary>Question 2 is open, so the counts follow the existing Student Units rules: Passed, or a competent grade (CBC, PP or GC), is
    /// completed. Credited and Exempt are credited. Each unit keeps its own status, so the meaning can change later without losing data.</summary>
    public static bool IsCompleted(ProgressUnit u) => u.Status.Equals("Passed", StringComparison.OrdinalIgnoreCase)
        || (!u.Status.Equals("Planned", StringComparison.OrdinalIgnoreCase) && u.Grade.ToUpperInvariant() is "CBC" or "PP" or "GC");
    public static bool IsCredited(ProgressUnit u) => u.Status.Equals("Credited", StringComparison.OrdinalIgnoreCase) || u.Status.Equals("Exempt", StringComparison.OrdinalIgnoreCase);

    /// <summary>The records from the rows the Unit Report import kept. The built-in test student is never written.</summary>
    public static IReadOnlyList<ProgressRecord> FromRows(Guid importId, IEnumerable<IReadOnlyDictionary<string, object?>> rows, Func<string, (string BlockGroup, string Qualification, decimal? Hours)>? profile = null)
    {
        var list = new List<ProgressRecord>();
        foreach (var g in rows.GroupBy(r => StudentId.Normalize(Cell(r, "Student ID"))).Where(g => g.Key.Length > 0))
        {
            var p = profile?.Invoke(g.Key) ?? ("", "", null);
            var block = Cell(g.First(), "BlkGrp Block Group Code") is { Length: > 0 } b ? b : p.BlockGroup;
            if (FrankTestStudent.IsTestStudent(g.Key, block)) continue;
            var units = g.Select(r => new ProgressUnit(UnitReportImporter.NormalizeUnitCode(Cell(r, "Study Package Code")).ToUpperInvariant(), Cell(r, "Student Study Package Status"), Cell(r, "Grade Code").ToUpperInvariant()))
                .Where(u => u.Code.Length > 0).GroupBy(u => u.Code).Select(x => x.First()).OrderBy(u => u.Code, StringComparer.Ordinal).ToList();
            list.Add(new ProgressRecord(importId, g.Key, block, p.Qualification, units.Count(IsCompleted), units.Count(u => !IsCompleted(u) && IsCredited(u)), units, p.Hours));
        }
        return list.OrderBy(r => r.StudentId, StringComparer.Ordinal).ToList();
    }

    /// <summary>SHA-256 of the normalised content: students and units sorted, case and spaces normalised. The file name and time are not part of it.</summary>
    public static string ContentHash(IEnumerable<ProgressRecord> records)
    {
        var sb = new StringBuilder();
        foreach (var r in records.OrderBy(r => r.StudentId, StringComparer.Ordinal))
        {
            sb.Append(r.StudentId).Append('|');
            foreach (var u in r.Units.OrderBy(u => u.Code, StringComparer.Ordinal)) sb.Append(u.Code).Append(':').Append(u.Status.Trim().ToUpperInvariant()).Append(':').Append(u.Grade.Trim().ToUpperInvariant()).Append(',');
            sb.Append('\n');
        }
        return Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(sb.ToString())));
    }

    public static string UnitsJson(IReadOnlyList<ProgressUnit> units) => JsonSerializer.Serialize(units.Select(u => new[] { u.Code, u.Status, u.Grade }));
    public static IReadOnlyList<ProgressUnit> ParseUnits(string? json)
    {
        if (string.IsNullOrWhiteSpace(json)) return [];
        try { return JsonSerializer.Deserialize<string[][]>(json)!.Where(a => a.Length >= 3).Select(a => new ProgressUnit(a[0], a[1], a[2])).ToList(); } catch { return []; }
    }

    public static string DefaultLabel(DateTimeOffset now) => "Unit Report " + now.ToString("MMM yyyy", CultureInfo.GetCultureInfo("en-AU"));
    static string D(DateTimeOffset t) => t.ToString("d/MM/yyyy", CultureInfo.GetCultureInfo("en-AU"));

    /// <summary>Records one import after the Unit Report import finished. The same content again adds nothing. A correction is kept beside
    /// the original. Returns the line for the import log.</summary>
    public static async Task<string> RecordAsync(IProgressHistoryStore store, IEnumerable<IReadOnlyDictionary<string, object?>> keptRows, string fileName, string by, DateTimeOffset now,
        Func<string, (string BlockGroup, string Qualification, decimal? Hours)>? profile = null, DateTimeOffset? agreementsImportedUtc = null, Guid? correctionOf = null, string correctionReason = "", string? label = null, CancellationToken ct = default)
    {
        try
        {
            var id = Guid.NewGuid();
            var recs = FromRows(id, keptRows, profile);
            if (recs.Count == 0) return "Progress history not recorded: the report had no students.";
            var hash = ContentHash(recs);
            var imports = await store.ImportsAsync(ct);
            if (correctionOf is null && imports.FirstOrDefault(i => i.CorrectionOf is null && i.ContentSha256 == hash) is { } same)
                return $"Progress history: this report matches the report recorded on {D(same.ImportedUtc)}. Nothing was added.";
            if (correctionOf is { } c && imports.All(i => i.ImportId != c)) return "Progress history not recorded: the import it corrects was not found.";
            await store.AddAsync(new ProgressImport(id, now, by, Path.GetFileName(fileName), label ?? DefaultLabel(now), hash, recs.Count, correctionOf, correctionReason.Trim(), agreementsImportedUtc), recs, ct);
            return correctionOf is null ? $"Progress history recorded for {recs.Count} students." : $"Progress history recorded for {recs.Count} students as a correction.";
        }
        catch (Exception ex) { return "Progress history not recorded. Import the Unit Report again to record it. " + ex.Message; }
    }

    /// <summary>The imports in date order with each corrected import replaced by its latest correction.</summary>
    public static IReadOnlyList<ProgressImport> Effective(IEnumerable<ProgressImport> imports)
    {
        var all = imports.ToList();
        var replaced = all.Where(i => i.CorrectionOf is not null).GroupBy(i => i.CorrectionOf!.Value).ToDictionary(g => g.Key, g => g.OrderBy(x => x.ImportedUtc).Last());
        return all.Where(i => i.CorrectionOf is null).Select(i => replaced.TryGetValue(i.ImportId, out var c) ? c : i).OrderBy(i => i.ImportedUtc).ToList();
    }

    /// <summary>One row of one student's history (newest first on screen).</summary>
    public sealed record HistoryRow(ProgressImport Import, ProgressRecord Record, int? Change, IReadOnlyList<string> NewUnits, bool IsCorrection);

    public static IReadOnlyList<HistoryRow> StudentHistory(string studentId, IReadOnlyList<ProgressImport> imports, IReadOnlyList<ProgressRecord> records)
    {
        var id = StudentId.Normalize(studentId);
        if (FrankTestStudent.IsTestStudent(id)) return [];
        var byImport = records.Where(r => r.StudentId == id).ToDictionary(r => r.ImportId);
        var rows = new List<HistoryRow>(); ProgressRecord? prev = null;
        foreach (var i in Effective(imports))
        {
            if (!byImport.TryGetValue(i.ImportId, out var r)) continue;
            var fresh = prev is null ? [] : r.Units.Where(IsCompleted).Select(u => u.Code).Except(prev.Units.Where(IsCompleted).Select(u => u.Code)).ToList();
            rows.Add(new HistoryRow(i, r, prev is null ? null : r.CompletedCount - prev.CompletedCount, fresh, i.CorrectionOf is not null));
            prev = r;
        }
        rows.Reverse();
        return rows;
    }

    public enum Flag { None, Amber, Red }
    /// <summary>Last progress is the first import where the completed count rose. Weeks without progress run to the latest import date.
    /// With one import only there is no change and no weeks (Not enough history).</summary>
    public sealed record Summary(string StudentId, string BlockGroup, string Qualification, int Completed, int Credited, int? Change, DateTimeOffset? LastProgress,
        int? WeeksWithoutProgress, bool SinceFirstRecord, int Imports, Flag Level, decimal? Hours);

    public static Summary? Summarise(IReadOnlyList<HistoryRow> newestFirst)
    {
        if (newestFirst.Count == 0) return null;
        var latest = newestFirst[0]; var chron = newestFirst.Reverse().ToList();
        DateTimeOffset? last = null;
        for (var k = 1; k < chron.Count; k++) if (chron[k].Record.CompletedCount > chron[k - 1].Record.CompletedCount) last = chron[k].Import.ImportedUtc;
        var since = last is null; var from = last ?? chron[0].Import.ImportedUtc;
        int? weeks = chron.Count < 2 ? null : (int)Math.Floor((latest.Import.ImportedUtc - from).TotalDays / 7);
        var level = weeks is null ? Flag.None : weeks >= RedWeeks ? Flag.Red : weeks >= AmberWeeks ? Flag.Amber : Flag.None;
        return new Summary(latest.Record.StudentId, latest.Record.BlockGroup, latest.Record.Qualification, latest.Record.CompletedCount, latest.Record.CreditedCount,
            latest.Change, last, weeks, since, chron.Count, level, latest.Record.CourseHoursCompleted);
    }

    public static IReadOnlyList<Summary> Summaries(IReadOnlyList<ProgressImport> imports, IReadOnlyList<ProgressRecord> records, Func<string, bool> visible) =>
        records.Select(r => r.StudentId).Distinct().Where(s => !FrankTestStudent.IsTestStudent(s) && visible(s))
            .Select(s => Summarise(StudentHistory(s, imports, records))).OfType<Summary>().OrderBy(s => s.StudentId, StringComparer.Ordinal).ToList();

    /// <summary>The No recent progress tab. Students with fewer than 2 imports in the period are listed separately as Not enough history.
    /// Completed students are left out.</summary>
    public static (IReadOnlyList<Summary> Flagged, IReadOnlyList<Summary> NotEnough) NoRecentProgress(IReadOnlyList<ProgressImport> imports, IReadOnlyList<ProgressRecord> records,
        int periodWeeks, Func<string, bool> visible, Func<string, bool>? completed = null)
    {
        var eff = Effective(imports);
        if (eff.Count == 0) return ([], []);
        var latest = eff[^1].ImportedUtc; var start = latest.AddDays(-7 * periodWeeks);
        var inPeriod = eff.Where(i => i.ImportedUtc >= start).Select(i => i.ImportId).ToHashSet();
        var flagged = new List<Summary>(); var notEnough = new List<Summary>();
        foreach (var s in Summaries(imports, records, visible))
        {
            if (completed?.Invoke(s.StudentId) == true) continue;
            var n = records.Count(r => r.StudentId == s.StudentId && inPeriod.Contains(r.ImportId));
            if (n < 2) { notEnough.Add(s); continue; }
            if (s.WeeksWithoutProgress >= periodWeeks) flagged.Add(s);
        }
        return (flagged.OrderByDescending(s => s.WeeksWithoutProgress).ThenBy(s => s.StudentId, StringComparer.Ordinal).ToList(), notEnough);
    }

    /// <summary>Owner and Managers see every group, Admins with Student Reporting access too, teachers their own block groups only.</summary>
    public static bool SeesAll(bool ownerOrManager, bool adminWithStudentReporting) => ownerOrManager || adminWithStudentReporting;

    /// <summary>ID search: a full or partial ID. One match opens the student straight away. Outside the person's groups reads as not found.</summary>
    public static IReadOnlyList<string> Search(string text, IEnumerable<string> visibleStudentIds)
    {
        var t = new string((text ?? "").Where(char.IsDigit).ToArray());
        if (t.Length == 0) return [];
        var ids = visibleStudentIds.Where(s => !FrankTestStudent.IsTestStudent(s)).Distinct().ToList();
        var exact = ids.Where(s => s == StudentId.Normalize(t)).ToList();
        return exact.Count > 0 ? exact : ids.Where(s => s.Contains(t, StringComparison.Ordinal)).OrderBy(s => s, StringComparer.Ordinal).ToList();
    }
}

/// <summary>SharePoint (and the SQL Student Reporting store when the schema 4 tables are not there): one SAR_ProgressHistory row per import
/// header and one per student record. Kind says which. Student ID and Import ID are indexed.</summary>
public sealed class SiteProgressHistoryStore(ISiteStore store) : IProgressHistoryStore
{
    static string S(IReadOnlyDictionary<string, object?> r, string k) => r.TryGetValue(k, out var v) && v is not null ? Convert.ToString(v, CultureInfo.InvariantCulture) ?? "" : "";
    async Task<IReadOnlyList<IReadOnlyDictionary<string, object?>>> Rows(CancellationToken ct)
    {
        try { return await store.ExistsAsync(ProgressHistory.ListTitle, ct) ? await store.GetItemsAsync(ProgressHistory.ListTitle, ct) : []; }
        catch { return []; }
    }
    public async Task<IReadOnlyList<ProgressImport>> ImportsAsync(CancellationToken ct = default) =>
        (await Rows(ct)).Where(r => S(r, "Kind") == "Import").Select(r =>
        {
            var j = JsonSerializer.Deserialize<ProgressImport>(S(r, "Data"))!;
            return j;
        }).ToList();
    public async Task<IReadOnlyList<ProgressRecord>> RecordsAsync(string? studentId = null, CancellationToken ct = default)
    {
        var id = studentId is null ? null : StudentId.Normalize(studentId);
        return (await Rows(ct)).Where(r => S(r, "Kind") == "Record" && (id is null || S(r, "Student ID") == id)).Select(r =>
        {
            var d = JsonSerializer.Deserialize<Rec>(S(r, "Data"))!;
            return new ProgressRecord(Guid.Parse(S(r, "Import ID")), S(r, "Student ID"), d.BlockGroup, d.Qualification, d.Completed, d.Credited, ProgressHistory.ParseUnits(d.Units), d.Hours);
        }).ToList();
    }
    sealed record Rec(string BlockGroup, string Qualification, int Completed, int Credited, string Units, decimal? Hours);
    public async Task AddAsync(ProgressImport import, IReadOnlyList<ProgressRecord> records, CancellationToken ct = default)
    {
        if (!await store.ExistsAsync(ProgressHistory.ListTitle, ct)) await store.CreateListAsync(ProgressHistorySchema.List, ct);
        var items = new List<IReadOnlyDictionary<string, object?>>();
        foreach (var r in records)
            items.Add(new Dictionary<string, object?> { ["Title"] = import.ImportId.ToString("N"), ["Kind"] = "Record", ["Import ID"] = import.ImportId.ToString(), ["Student ID"] = r.StudentId,
                ["Data"] = JsonSerializer.Serialize(new Rec(r.BlockGroup, r.Qualification, r.CompletedCount, r.CreditedCount, ProgressHistory.UnitsJson(r.Units), r.CourseHoursCompleted)) });
        await store.AddItemsAsync(ProgressHistory.ListTitle, items, ct);
        // The header goes last, so a half-written import is never read as recorded.
        await store.AddItemsAsync(ProgressHistory.ListTitle, [new Dictionary<string, object?> { ["Title"] = import.ImportId.ToString("N"), ["Kind"] = "Import", ["Import ID"] = import.ImportId.ToString(), ["Student ID"] = "", ["Data"] = JsonSerializer.Serialize(import) }], ct);
    }
}

public static class ProgressHistorySchema
{
    public static readonly ListDefinition List = new(ProgressHistory.ListTitle, "4.0.0: Student progress history, one row per recorded Unit Report import and per student. Written once.",
    [
        new ColumnDefinition("Kind", ColumnType.Text),
        new ColumnDefinition("Import ID", ColumnType.Text, Indexed: true),
        new ColumnDefinition("Student ID", ColumnType.Text, Indexed: true),
        new ColumnDefinition("Data", ColumnType.Note),
    ]);
}
