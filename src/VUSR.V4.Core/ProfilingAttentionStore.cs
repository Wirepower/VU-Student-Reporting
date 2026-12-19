using System.Text.Json;

namespace VUSR.SharePoint.Core;

/// <summary>4.0.0 Profiling attention: the saved results, scan history, auto scan setting and scan lock. One list on the Student Reporting
/// store ("Hub Profiling Attention"), the same way as the 4.0.0 Unit Additions records: on SQL Server these are rows in the existing
/// dbo.SrItems table (no new SQL table, no SQL set-up). The list is created the first time it is used. Records are JSON in one Data column,
/// keyed by RecordType and Key. Reads skip the in-app cache so every PC sees another PC's lock and results.</summary>
public sealed class ProfilingAttentionStore
{
    public const string ListTitle = "Hub Profiling Attention";
    public const string RecordType = "RecordType", RecordKey = "RecordKey", Data = "Data";
    public const string ResultType = "result", HistoryType = "history", SettingsType = "settings", LockType = "lock";
    /// <summary>4.0.0 profiling exceptions (approved 7:45pm): one record per student, kept for good so the Reviews count survives.</summary>
    public const string ExceptionType = "exception";
    const string SettingsKey = "auto-scan", LockKey = "scan-lock";

    readonly ISiteStore _store;
    readonly SemaphoreSlim _write = new(1, 1);
    Dictionary<string, object>? _ids;

    public ProfilingAttentionStore(ISiteStore store) => _store = store is CachingSiteStore c ? c.Inner : store;

    public static ListDefinition Definition => new(ListTitle, "4.0.0 Profiling attention results, scan history, auto scan and profiling exceptions (Electrotechnology Hub)",
    [
        new ColumnDefinition(RecordType, ColumnType.Text, RecordType, Indexed: true),
        new ColumnDefinition(RecordKey, ColumnType.Text, RecordKey, Indexed: true),
        new ColumnDefinition(Data, ColumnType.Note, Data),
    ]);

    static string Text(IReadOnlyDictionary<string, object?> r, string k) => r.TryGetValue(k, out var v) ? v?.ToString() ?? "" : "";
    static string Id(string type, string key) => type + "|" + key;

    async Task EnsureAsync(CancellationToken ct)
    {
        if (!await _store.ExistsAsync(ListTitle, ct).ConfigureAwait(false)) await _store.CreateListAsync(Definition, ct).ConfigureAwait(false);
    }

    async Task<IReadOnlyList<IReadOnlyDictionary<string, object?>>> RowsAsync(CancellationToken ct)
    {
        if (!await _store.ExistsAsync(ListTitle, ct).ConfigureAwait(false)) return [];
        var rows = await _store.GetItemsAsync(ListTitle, ct).ConfigureAwait(false);
        var ids = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        foreach (var r in rows)
            if (r.TryGetValue("ID", out var id) && id is not null) ids.TryAdd(Id(Text(r, RecordType), Text(r, RecordKey)), id);
        _ids = ids;
        return rows;
    }

    static T? Parse<T>(string json) where T : class
    {
        try { return string.IsNullOrWhiteSpace(json) ? null : JsonSerializer.Deserialize<T>(json, ProfilingAttention.Json); }
        catch (JsonException) { return null; }
    }

    static IEnumerable<T> Of<T>(IEnumerable<IReadOnlyDictionary<string, object?>> rows, string type) where T : class =>
        rows.Where(r => Text(r, RecordType) == type).Select(r => Parse<T>(Text(r, Data))).OfType<T>();

    /// <summary>Everything the tab shows, in one read. Opening the tab never calls Exemplar.</summary>
    public async Task<(IReadOnlyList<AttentionResult> Results, IReadOnlyList<AttentionScanHistory> History, AutoScanSettings Auto, AttentionScanLock? Lock)> LoadAsync(CancellationToken ct = default)
    {
        var rows = await RowsAsync(ct).ConfigureAwait(false);
        return (Of<AttentionResult>(rows, ResultType).ToList(),
            Of<AttentionScanHistory>(rows, HistoryType).OrderByDescending(h => h.FinishedUtc).ToList(),
            Of<AutoScanSettings>(rows, SettingsType).FirstOrDefault() ?? new AutoScanSettings(),
            Of<AttentionScanLock>(rows, LockType).FirstOrDefault());
    }

    async Task UpsertAsync(string type, string key, object value, CancellationToken ct)
    {
        await _write.WaitAsync(ct).ConfigureAwait(false);
        try
        {
            await EnsureAsync(ct).ConfigureAwait(false);
            if (_ids is null) await RowsAsync(ct).ConfigureAwait(false);
            var fields = new Dictionary<string, object?>
            {
                ["Title"] = type + " " + key, [RecordType] = type, [RecordKey] = key,
                [Data] = JsonSerializer.Serialize(value, value.GetType(), ProfilingAttention.Json),
            };
            if (_ids!.TryGetValue(Id(type, key), out var id)) await _store.UpdateItemFieldsAsync(ListTitle, id, fields, ct).ConfigureAwait(false);
            else
            {
                await _store.AddItemsAsync(ListTitle, [fields], ct).ConfigureAwait(false);
                await RowsAsync(ct).ConfigureAwait(false);   // pick up the new item's ID
            }
        }
        finally { _write.Release(); }
    }

    /// <summary>Saved as each student finishes, so Cancel or a crash keeps what has already been checked.</summary>
    public Task SaveResultAsync(AttentionResult r, CancellationToken ct = default) => UpsertAsync(ResultType, StudentId.Normalize(r.StudentId), r, ct);
    public Task SaveHistoryAsync(AttentionScanHistory h, CancellationToken ct = default) => UpsertAsync(HistoryType, h.ScanId.ToString("N"), h, ct);
    public Task SaveAutoAsync(AutoScanSettings s, CancellationToken ct = default) => UpsertAsync(SettingsType, SettingsKey, s, ct);
    public Task SaveExceptionAsync(ProfilingException e, CancellationToken ct = default) => UpsertAsync(ExceptionType, StudentId.Normalize(e.StudentId), e, ct);

    /// <summary>Every exception record (in force, review due and ended). Opening the page never calls Exemplar.</summary>
    public async Task<IReadOnlyList<ProfilingException>> LoadExceptionsAsync(CancellationToken ct = default) =>
        Of<ProfilingException>(await RowsAsync(ct).ConfigureAwait(false), ExceptionType).ToList();

    /// <summary>The saved results without students whose exception is in force today: what teachers, the main list and the totals use.</summary>
    public async Task<(IReadOnlyList<AttentionResult> Shown, IReadOnlySet<string> InForce, IReadOnlyList<ProfilingException> Exceptions)> LoadForTeachersAsync(DateOnly today, CancellationToken ct = default)
    {
        var rows = await RowsAsync(ct).ConfigureAwait(false);
        var ex = Of<ProfilingException>(rows, ExceptionType).ToList();
        var inForce = ProfilingExceptions.InForceIds(ex, today);
        return (ProfilingExceptions.WithoutInForce(Of<AttentionResult>(rows, ResultType), inForce), inForce, ex);
    }

    /// <summary>The review-date re-check after a scan: each exception whose review date has passed is cleared or ends (back on the list) from the
    /// student's fresh result. Returns how many changed.</summary>
    public async Task<int> ApplyReviewsAsync(IEnumerable<AttentionResult> fresh, DateOnly today, CancellationToken ct = default)
    {
        var all = await LoadExceptionsAsync(ct).ConfigureAwait(false);
        var due = all.Where(e => ProfilingExceptions.ReviewDue(e, today)).ToDictionary(e => StudentId.Normalize(e.StudentId), StringComparer.Ordinal);
        if (due.Count == 0) return 0;
        var n = 0;
        foreach (var r in fresh)
            if (due.TryGetValue(StudentId.Normalize(r.StudentId), out var e) && ProfilingExceptions.ReCheck(e, r, today) is { } changed)
            {
                await SaveExceptionAsync(changed, ct).ConfigureAwait(false);
                n++;
            }
        return n;
    }

    /// <summary>Takes the one-scan lock, or returns the other PC's fresh lock. Written, then read back, so two PCs starting together don't both run.</summary>
    public async Task<(bool Acquired, AttentionScanLock? Other)> TryLockAsync(AttentionScanLock mine, CancellationToken ct = default)
    {
        var (_, _, _, current) = await LoadAsync(ct).ConfigureAwait(false);
        if (ProfilingAttention.HeldByOther(current, mine.Token, DateTimeOffset.UtcNow)) return (false, current);
        await UpsertAsync(LockType, LockKey, mine, ct).ConfigureAwait(false);
        var (_, _, _, after) = await LoadAsync(ct).ConfigureAwait(false);
        return after?.Token == mine.Token ? (true, null) : (false, after);
    }

    public Task HeartbeatAsync(AttentionScanLock mine, CancellationToken ct = default) => UpsertAsync(LockType, LockKey, mine with { HeartbeatUtc = DateTimeOffset.UtcNow }, ct);
    /// <summary>Releases the lock only while this scan still holds it (a stale lock another PC has since taken is left alone).</summary>
    public async Task ReleaseAsync(AttentionScanLock mine, CancellationToken ct = default)
    {
        var (_, _, _, current) = await LoadAsync(ct).ConfigureAwait(false);
        if (current is not null && current.Token != mine.Token) return;
        await UpsertAsync(LockType, LockKey, mine with { Released = true, HeartbeatUtc = DateTimeOffset.UtcNow }, ct).ConfigureAwait(false);
    }
}
