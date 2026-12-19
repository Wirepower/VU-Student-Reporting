using System.Diagnostics;
using System.Text;
using ExcelDataReader;

namespace VUSR.SharePoint.Core;

public sealed class WorkbookTable
{
    public required IReadOnlyList<string> Headers { get; init; }
    public required IReadOnlyList<IReadOnlyList<object?>> Rows { get; init; }
    public int HeaderRowNumber { get; init; } = 1;
}

public static class WorkbookReader
{
    private static readonly object EncodingLock = new();
    private static bool _encodingRegistered;


    /// <summary>Reads every worksheet. CSV files are returned as a single sheet named after the file.</summary>
    public static IReadOnlyList<(string Name, IReadOnlyList<IReadOnlyList<object?>> Rows)> ReadAllSheets(string path)
    {
        var ext = Path.GetExtension(path);
        if (string.Equals(ext, ".csv", StringComparison.OrdinalIgnoreCase))
        {
            var csv = ReadCsv(path);
            var name = Path.GetFileNameWithoutExtension(path);
            return new[] { (name, csv.Rows) };
        }
        if (string.Equals(ext, ".xls", StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("The old Excel 97–2003 format (.xls) is not supported. Save the file as an Excel workbook (.xlsx) or as CSV and try again.");

        EnsureEncoding();
        using var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var reader = ExcelReaderFactory.CreateReader(stream);
        var sheets = new List<(string Name, IReadOnlyList<IReadOnlyList<object?>> Rows)>();
        do
        {
            var rows = new List<IReadOnlyList<object?>>();
            while (reader.Read())
            {
                var cells = new object?[reader.FieldCount];
                for (var i = 0; i < reader.FieldCount; i++)
                    cells[i] = reader.GetValue(i);
                rows.Add(cells);
            }
            var name = string.IsNullOrWhiteSpace(reader.Name) ? $"Sheet{sheets.Count + 1}" : reader.Name.Trim();
            sheets.Add((name, rows));
        } while (reader.NextResult());
        return sheets;
    }

    /// <summary>Reads the first worksheet only (or a CSV). A later Search Criteria sheet is ignored.</summary>
    public static WorkbookTable ReadFirstSheet(string path)
    {
        var ext = Path.GetExtension(path);
        if (string.Equals(ext, ".csv", StringComparison.OrdinalIgnoreCase))
            return ReadCsv(path);
        if (string.Equals(ext, ".xls", StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("The old Excel 97–2003 format (.xls) is not supported. Save the file as an Excel workbook (.xlsx) or as CSV and try again.");

        EnsureEncoding();
        using var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var reader = ExcelReaderFactory.CreateReader(stream);
        var rows = new List<IReadOnlyList<object?>>();
        do
        {
            while (reader.Read())
            {
                var cells = new object?[reader.FieldCount];
                for (var i = 0; i < reader.FieldCount; i++)
                    cells[i] = reader.GetValue(i);
                rows.Add(cells);
            }
            break; // first sheet only
        } while (reader.NextResult());

        return new WorkbookTable
        {
            Headers = Array.Empty<string>(),
            Rows = rows,
            HeaderRowNumber = 0
        };
    }

    public static Dictionary<string, int> MapHeaderRow(IReadOnlyList<object?> row)
    {
        var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < row.Count; i++)
        {
            var header = StudentId.StripBom(row[i]?.ToString() ?? "").Trim();
            if (header.Length == 0 || map.ContainsKey(header)) continue;
            map[header] = i;
        }
        return map;
    }

    private static WorkbookTable ReadCsv(string path) =>
        new()
        {
            Headers = Array.Empty<string>(),
            Rows = CsvParser.ReadFile(path),
            HeaderRowNumber = 0
        };

    private static void EnsureEncoding()
    {
        if (_encodingRegistered) return;
        lock (EncodingLock)
        {
            if (_encodingRegistered) return;
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            _encodingRegistered = true;
        }
    }
}

public static class FieldComparer
{
    public static string Canonical(object? value)
    {
        if (value is null) return "";
        if (value is DateTime dt) return dt.ToString("yyyy-MM-ddTHH:mm:ss");
        if (value is DateTimeOffset dto) return dto.UtcDateTime.ToString("yyyy-MM-ddTHH:mm:ss");
        if (value is bool b) return b ? "1" : "0";
        if (value is double d) return d.ToString("G17", System.Globalization.CultureInfo.InvariantCulture);
        if (value is float f) return ((double)f).ToString("G17", System.Globalization.CultureInfo.InvariantCulture);
        if (value is decimal m) return m.ToString(System.Globalization.CultureInfo.InvariantCulture);
        if (value is int or long or short or byte) return Convert.ToInt64(value).ToString(System.Globalization.CultureInfo.InvariantCulture);
        return value.ToString()?.Trim() ?? "";
    }

    public static bool FieldsEqual(IReadOnlyDictionary<string, object?> left, IReadOnlyDictionary<string, object?> right, IEnumerable<string> keys)
    {
        foreach (var key in keys)
        {
            left.TryGetValue(key, out var a);
            right.TryGetValue(key, out var b);
            if (!string.Equals(Canonical(a), Canonical(b), StringComparison.Ordinal))
                return false;
        }
        return true;
    }
}

public sealed class SyncPlan
{
    public List<IReadOnlyDictionary<string, object?>> ToAdd { get; } = new();
    public List<(object Id, IReadOnlyDictionary<string, object?> Fields)> ToUpdate { get; } = new();
    public List<object> ToDelete { get; } = new();
    public int Unchanged { get; set; }

    public int ChangeCount => ToAdd.Count + ToUpdate.Count + ToDelete.Count;
}

public static class ListSynchronizer
{
    public static SyncPlan PlanByKey(
        IReadOnlyList<IReadOnlyDictionary<string, object?>> existing,
        IReadOnlyList<IReadOnlyDictionary<string, object?>> incoming,
        Func<IReadOnlyDictionary<string, object?>, string> keySelector,
        IEnumerable<string> compareKeys)
    {
        var keys = compareKeys.ToArray();
        var plan = new SyncPlan();
        var existingByKey = new Dictionary<string, IReadOnlyDictionary<string, object?>>(StringComparer.OrdinalIgnoreCase);
        foreach (var row in existing)
        {
            var key = keySelector(row);
            if (string.IsNullOrWhiteSpace(key) || existingByKey.ContainsKey(key)) continue;
            existingByKey[key] = row;
        }

        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var row in incoming)
        {
            var key = keySelector(row);
            if (string.IsNullOrWhiteSpace(key)) continue;
            seen.Add(key);
            if (!existingByKey.TryGetValue(key, out var current))
            {
                plan.ToAdd.Add(row);
                continue;
            }

            if (FieldComparer.FieldsEqual(current, row, keys))
            {
                plan.Unchanged++;
                continue;
            }

            current.TryGetValue("ID", out var id);
            plan.ToUpdate.Add((id ?? key, row));
        }

        foreach (var pair in existingByKey)
        {
            if (seen.Contains(pair.Key)) continue;
            pair.Value.TryGetValue("ID", out var id);
            if (id is not null) plan.ToDelete.Add(id);
        }

        return plan;
    }

    /// <summary>
    /// Full list replace that stays idempotent when the incoming rows match the
    /// stored rows as a multiset (used when a SQL export has more than one row
    /// for the same key, as StudentLogs does).
    /// </summary>
    public static SyncPlan PlanFullReplace(
        IReadOnlyList<IReadOnlyDictionary<string, object?>> existing,
        IReadOnlyList<IReadOnlyDictionary<string, object?>> incoming,
        IEnumerable<string> compareKeys)
    {
        var keys = compareKeys.ToArray();
        var plan = new SyncPlan();
        if (ContentMultisetEqual(existing, incoming, keys))
        {
            plan.Unchanged = incoming.Count;
            return plan;
        }

        foreach (var row in existing)
        {
            if (row.TryGetValue("ID", out var id) && id is not null)
                plan.ToDelete.Add(id);
        }

        plan.ToAdd.AddRange(incoming);
        return plan;
    }

    public static bool ContentMultisetEqual(
        IReadOnlyList<IReadOnlyDictionary<string, object?>> left,
        IReadOnlyList<IReadOnlyDictionary<string, object?>> right,
        IReadOnlyList<string> keys)
    {
        if (left.Count != right.Count) return false;
        var a = left.Select(row => Signature(row, keys)).OrderBy(s => s, StringComparer.Ordinal).ToList();
        var b = right.Select(row => Signature(row, keys)).OrderBy(s => s, StringComparer.Ordinal).ToList();
        return a.SequenceEqual(b, StringComparer.Ordinal);
    }

    private static string Signature(IReadOnlyDictionary<string, object?> row, IReadOnlyList<string> keys)
    {
        var parts = new string[keys.Count];
        for (var i = 0; i < keys.Count; i++)
        {
            row.TryGetValue(keys[i], out var value);
            parts[i] = FieldComparer.Canonical(value);
        }
        return string.Join('', parts);
    }

    public const int GraphBatchSize = 20;
    public const int GraphBatchParallelism = 4;

    public static Task ApplyAsync(
        ISiteStore store,
        string listTitle,
        SyncPlan plan,
        IProgress<ProvisionProgress>? progress = null,
        CancellationToken cancellationToken = default)
    {
        // A monthly re-import that matches the list must not open a transaction or lock the table.
        if (plan.ChangeCount == 0)
            return Task.CompletedTask;

        // Adds and updates run before deletes. PlanByKey records a same-key replace as an update of the
        // existing item id (not a delete plus an add), so the new values are written onto the row that is
        // already there and a second row with that key is never inserted. On SharePoint a failed add or
        // update therefore never reaches the deletes. A store that can (SQL Server, the local file store)
        // runs the whole sync in one transaction, so a failure rolls the adds and updates back as well.
        var atomic = AtomicStore(store);
        if (atomic is null)
            return ApplyCoreAsync(store, listTitle, plan, progress, cancellationToken);

        return atomic.ExecuteSyncTransactionAsync(
            ct => ApplyCoreAsync(store, listTitle, plan, progress, ct),
            cancellationToken);
    }

    /// <summary>The first store in the wrapper chain (cache, Timetable-backed) that can commit a sync atomically.</summary>
    private static IAtomicListSync? AtomicStore(ISiteStore store)
    {
        for (ISiteStore? current = store; current is not null; current = (current as IWrapsSiteStore)?.Inner)
            if (current is IAtomicListSync atomic)
                return atomic;
        return null;
    }

    private static async Task ApplyCoreAsync(
        ISiteStore store,
        string listTitle,
        SyncPlan plan,
        IProgress<ProvisionProgress>? progress,
        CancellationToken cancellationToken)
    {
        var total = plan.ToAdd.Count + plan.ToUpdate.Count + plan.ToDelete.Count;
        var current = 0;
        var started = Stopwatch.StartNew();

        if (plan.ToAdd.Count > 0)
            await ApplyChunksAsync(plan.ToAdd, "Adding", async chunk =>
            {
                await store.AddItemsAsync(listTitle, chunk, cancellationToken).ConfigureAwait(false);
            }).ConfigureAwait(false);

        if (plan.ToUpdate.Count > 0)
            await ApplyChunksAsync(plan.ToUpdate, "Updating", async chunk =>
            {
                await store.UpdateItemsAsync(listTitle, chunk, cancellationToken).ConfigureAwait(false);
            }).ConfigureAwait(false);

        if (plan.ToDelete.Count > 0)
            await ApplyChunksAsync(plan.ToDelete, "Removing", async chunk =>
            {
                await store.DeleteItemsAsync(listTitle, chunk, cancellationToken).ConfigureAwait(false);
            }).ConfigureAwait(false);

        async Task ApplyChunksAsync<T>(IReadOnlyList<T> items, string verb, Func<IReadOnlyList<T>, Task> write)
        {
            var size = GraphBatchSize;
            var degree = Math.Max(1, GraphBatchParallelism);
            for (var i = 0; i < items.Count; i += size * degree)
            {
                var wave = new List<(int Count, IReadOnlyList<T> Chunk)>();
                for (var w = 0; w < degree && i + w * size < items.Count; w++)
                {
                    var n = Math.Min(size, items.Count - (i + w * size));
                    wave.Add((n, items.Skip(i + w * size).Take(n).ToList()));
                }

                var waveCount = 0;
                foreach (var part in wave) waveCount += part.Count;
                current += waveCount;
                Report();

                using var pulse = new CancellationTokenSource();
                var heartbeat = HeartbeatAsync(pulse.Token);
                try
                {
                    await Task.WhenAll(wave.Select(part => write(part.Chunk))).ConfigureAwait(false);
                }
                finally
                {
                    pulse.Cancel();
                    try { await heartbeat.ConfigureAwait(false); } catch (OperationCanceledException) { /* expected */ }
                }
                Report();

                void Report()
                {
                    progress?.Report(new ProvisionProgress(
                        ProgressLine(verb, current, total, listTitle, started.Elapsed),
                        current,
                        Math.Max(total, 1)));
                }

                async Task HeartbeatAsync(CancellationToken token)
                {
                    try
                    {
                        while (true)
                        {
                            await Task.Delay(TimeSpan.FromSeconds(5), token).ConfigureAwait(false);
                            Report();
                        }
                    }
                    catch (OperationCanceledException) { /* wave finished */ }
                }
            }
        }
    }

    public static string ProgressLine(string verb, int current, int total, string listTitle, TimeSpan elapsed)
    {
        var message = verb + " " + current + " of " + total + " row(s) in " + listTitle + "…";
        if (elapsed > TimeSpan.FromSeconds(1) && current > 0)
        {
            message += " " + FormatDuration(elapsed) + " elapsed";
            if (current < total)
            {
                var remaining = TimeSpan.FromTicks((long)(elapsed.Ticks * (total - current) / (double)current));
                if (remaining > TimeSpan.Zero)
                    message += ", about " + FormatDuration(remaining) + " left";
            }
        }
        return message;
    }

    public static string FormatDuration(TimeSpan value)
    {
        if (value < TimeSpan.Zero) value = TimeSpan.Zero;
        var totalMin = (int)value.TotalMinutes;
        var sec = value.Seconds;
        if (totalMin <= 0) return (sec <= 0 ? 0 : sec) + "s";
        return sec == 0 ? totalMin + " min" : totalMin + " min " + sec + "s";
    }

    /// <summary>Rough SharePoint timing: Graph batches of 20, up to 4 at a time, about 0.8 seconds per wave plus a little overhead.</summary>
    public static TimeSpan EstimateSharePointDuration(int operations)
    {
        if (operations <= 0) return TimeSpan.Zero;
        var batches = (int)Math.Ceiling(operations / (double)GraphBatchSize);
        var waves = (int)Math.Ceiling(batches / (double)GraphBatchParallelism);
        return TimeSpan.FromSeconds(1.2 + waves * 0.8);
    }
}
