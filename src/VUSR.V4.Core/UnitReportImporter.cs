using System.Globalization;

namespace VUSR.SharePoint.Core;

public sealed class UnitReportImporter
{
    public static readonly string[] RequiredHeaders =
    {
        "Student ID",
        "Study Package Code",
        "Grade Code",
        "Student Study Package Status",
        "Contact Student Address Line 1",
        "Contact Suburb/Town",
        "Contact State",
        "Contact Postcode"
    };

    private readonly ISiteStore _store;

    public UnitReportImporter(ISiteStore store) => _store = store;

    public ImportResult Preview(string path) => Parse(path);

    public async Task<ImportResult> ImportAsync(
        string path,
        IProgress<ProvisionProgress>? progress = null,
        CancellationToken cancellationToken = default)
    {
        var parsed = Parse(path);
        if (!parsed.Succeeded) return parsed;
        return await ApplyAsync(parsed, progress, cancellationToken).ConfigureAwait(false);
    }

    public ImportResult Parse(string path)
    {
        var table = WorkbookReader.ReadFirstSheet(path);
        if (table.Rows.Count == 0)
            return Fail("The Unit Report file is empty.");

        var headerIndex = DetectHeaderRow(table.Rows);
        if (headerIndex < 0)
            return Fail("Could not detect the Unit Report header row. The first sheet should have 'BlkGrp Block Group Code' and 'Study Package Code' (or Student ID, Study Package Code, Grade Code and Student Study Package Status) in the first rows.");

        var headerMap = WorkbookReader.MapHeaderRow(table.Rows[headerIndex]);
        var missing = RequiredHeaders.Where(h => !headerMap.ContainsKey(h)).ToArray();
        if (missing.Length > 0)
            return Fail("Required column(s) missing: " + string.Join(", ", missing) + ". The whole file was not imported.");

        var skips = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var rowsRead = 0;
        var bestRow = new Dictionary<string, IReadOnlyDictionary<string, object?>>(StringComparer.OrdinalIgnoreCase);
        var bestPri = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

        for (var i = headerIndex + 1; i < table.Rows.Count; i++)
        {
            rowsRead++;
            var raw = table.Rows[i];
            var row = RowToDictionary(raw, headerMap);
            if (row.Values.All(IsBlank))
            {
                Bump(skips, "empty rows");
                continue;
            }

            if (!RowQualifies(row))
            {
                Bump(skips, "did not meet grade/status filter");
                continue;
            }

            var sid = StudentId.Normalize(Get(row, "Student ID"));
            var unit = NormalizeUnitCode(CellTrim(row, "Study Package Code"));
            if (string.IsNullOrWhiteSpace(sid) || string.IsNullOrWhiteSpace(unit))
            {
                Bump(skips, "blank Student ID or unit code");
                continue;
            }

            row["Student ID"] = sid;
            row["Study Package Code"] = unit;
            var key = sid + "|" + unit;
            var priority = UploadRowPriority(row);
            if (!bestPri.TryGetValue(key, out var current) || priority > current)
            {
                if (bestPri.ContainsKey(key))
                    Bump(skips, "duplicate student + unit (kept the higher-priority row)");
                bestPri[key] = priority;
                bestRow[key] = row;
            }
            else
            {
                Bump(skips, "duplicate student + unit (kept the higher-priority row)");
            }
        }

        var kept = bestRow.Values.ToList();
        var students = kept.Select(r => (string)r["Student ID"]!).Distinct(StringComparer.OrdinalIgnoreCase).Count();
        var blocks = kept
            .Select(r => Convert.ToString(Get(r, "BlkGrp Block Group Code"), System.Globalization.CultureInfo.InvariantCulture)?.Trim() ?? "")
            .Where(s => s.Length > 0)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .Count();
        return new ImportResult
        {
            Succeeded = true,
            Message = "Unit Report file was read and filtered successfully.",
            RowsRead = rowsRead,
            RowsKept = kept.Count,
            RowsSkipped = skips.Values.Sum(),
            SkipReasons = skips,
            DistinctStudents = students,
            DistinctBlocks = blocks,
            Log = new[]
            {
                $"Header row detected at row {headerIndex + 1}.",
                $"After filter and dedupe: {kept.Count} student+unit row(s) for {students} student(s)."
            },
            KeptRows = kept,
            SourcePath = path
        };
    }

    public async Task<ImportResult> ApplyAsync(
        ImportResult parsed,
        IProgress<ProvisionProgress>? progress = null,
        CancellationToken cancellationToken = default)
    {
        var started = DateTime.UtcNow;
        var log = new List<string>(parsed.Log);

        if (!await _store.ExistsAsync(SharePointSchema.StudentUnitsDatabase, cancellationToken).ConfigureAwait(false) ||
            !await _store.ExistsAsync(SharePointSchema.StudentLogs, cancellationToken).ConfigureAwait(false))
        {
            throw new InvalidOperationException("SharePoint lists are not set up. Run Check / Set up SharePoint first.");
        }

        var stagingRows = parsed.KeptRows.Select(r => (IReadOnlyDictionary<string, object?>)new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["Title"] = $"{r["Student ID"]} {r["Study Package Code"]}",
            ["Student ID"] = r["Student ID"],
            ["units"] = r["Study Package Code"]
        }).ToList();

        progress?.Report(new ProvisionProgress("Reading the current StudentUnitsDatabase…", 0, 4));
        var existingStaging = await _store.GetItemsAsync(SharePointSchema.StudentUnitsDatabase, cancellationToken).ConfigureAwait(false);
        var stagingPlan = ListSynchronizer.PlanByKey(
            existingStaging,
            stagingRows,
            row => StudentId.Normalize(Get(row, "Student ID")) + "|" + (Get(row, "units")?.ToString() ?? ""),
            new[] { "Student ID", "units" });
        log.Add($"Compared the file to {existingStaging.Count} existing staging row(s): {stagingPlan.ToAdd.Count} to add, {stagingPlan.ToUpdate.Count} to update, {stagingPlan.ToDelete.Count} to remove, {stagingPlan.Unchanged} unchanged.");
        progress?.Report(new ProvisionProgress(
            $"Writing only the changes to StudentUnitsDatabase… {stagingPlan.ToAdd.Count} add, {stagingPlan.ToUpdate.Count} update, {stagingPlan.ToDelete.Count} remove, {stagingPlan.Unchanged} unchanged.",
            0, 4));
        await ListSynchronizer.ApplyAsync(_store, SharePointSchema.StudentUnitsDatabase, stagingPlan, progress, cancellationToken).ConfigureAwait(false);
        log.Add($"Staging: {stagingPlan.ToAdd.Count} added, {stagingPlan.ToUpdate.Count} updated, {stagingPlan.ToDelete.Count} removed, {stagingPlan.Unchanged} unchanged.");

        var unitsByStudent = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
        var addressByStudent = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var row in parsed.KeptRows)
        {
            var sid = StudentId.Normalize(Get(row, "Student ID"));
            var unit = NormalizeUnitCode(Get(row, "Study Package Code")?.ToString());
            if (!unitsByStudent.TryGetValue(sid, out var set))
            {
                set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                unitsByStudent[sid] = set;
            }
            if (!string.IsNullOrWhiteSpace(unit)) set.Add(unit);

            // Last filtered row wins, same as v3.2 looping in file/filter order.
            addressByStudent[sid] = $"{CellTrim(row, "Contact Student Address Line 1")}, {CellTrim(row, "Contact Suburb/Town")}, {CellTrim(row, "Contact State")}, {CellTrim(row, "Contact Postcode")}";
        }

        progress?.Report(new ProvisionProgress("Updating StudentLogs unit flags and addresses…", 2, 4));
        var existingLogs = await _store.GetItemsAsync(SharePointSchema.StudentLogs, cancellationToken).ConfigureAwait(false);
        var logsBySid = new Dictionary<string, IReadOnlyDictionary<string, object?>>(StringComparer.OrdinalIgnoreCase);
        foreach (var row in existingLogs)
        {
            var sid = StudentId.Normalize(Get(row, "Student ID"));
            if (sid.Length > 0 && !logsBySid.ContainsKey(sid))
                logsBySid[sid] = row;
        }

        var logsAdded = 0;
        var logsUpdated = 0;
        var logsUnchanged = 0;
        var toAdd = new List<IReadOnlyDictionary<string, object?>>();
        var toUpdate = new List<(object Id, IReadOnlyDictionary<string, object?> Fields)>();

        foreach (var pair in unitsByStudent)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var sid = pair.Key;
            var flags = SharePointSchema.UnitCodes.ToDictionary(
                code => code,
                code => (object?)(pair.Value.Contains(code) ? 1 : 0),
                StringComparer.OrdinalIgnoreCase);
            addressByStudent.TryGetValue(sid, out var address);

            if (logsBySid.TryGetValue(sid, out var current))
            {
                current.TryGetValue("ID", out var id);
                var changed = false;
                var updates = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
                foreach (var flag in flags)
                {
                    current.TryGetValue(flag.Key, out var existing);
                    var newVal = flag.Value;
                    if (!StudentId.IsTruthyFlag(existing) && Convert.ToInt32(newVal) == 0) continue;
                    if (StudentId.IsTruthyFlag(existing) == (Convert.ToInt32(newVal) == 1)) continue;
                    updates[flag.Key] = newVal;
                    changed = true;
                }
                // Always compare address
                current.TryGetValue("StudentAddress", out var existingAddress);
                if (!string.Equals(FieldComparer.Canonical(existingAddress), FieldComparer.Canonical(address), StringComparison.Ordinal))
                {
                    updates["StudentAddress"] = address;
                    changed = true;
                }

                if (changed && id is not null)
                {
                    toUpdate.Add((id, updates));
                    logsUpdated++;
                }
                else logsUnchanged++;
            }
            else
            {
                var created = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
                {
                    ["Title"] = sid,
                    ["Student ID"] = sid,
                    ["StudentAddress"] = address,
                    ["Absent"] = 0,
                    ["Late Arrival"] = 0,
                    ["Early Departure"] = 0,
                    ["Yearly_Absent"] = 0,
                    ["Yearly_Late_Arrival"] = 0,
                    ["Yearly_Early_Departure"] = 0
                };
                foreach (var flag in flags)
                    created[flag.Key] = flag.Value;
                toAdd.Add(created);
                logsAdded++;
            }
        }

        if (toUpdate.Count > 0)
            await _store.UpdateItemsAsync(SharePointSchema.StudentLogs, toUpdate, cancellationToken).ConfigureAwait(false);
        if (toAdd.Count > 0)
            await _store.AddItemsAsync(SharePointSchema.StudentLogs, toAdd, cancellationToken).ConfigureAwait(false);

        var extraLine = await ApplyExtraUnitFlagsAsync(unitsByStudent, cancellationToken).ConfigureAwait(false);
        if (extraLine is not null) log.Add(extraLine);

        progress?.Report(new ProvisionProgress("Resetting stale AppTrain fields…", 3, 4));
        var resetCount = await ResetApptrainDataAsync(existingLogs, cancellationToken).ConfigureAwait(false);
        log.Add($"AppTrain reset applied to {resetCount} StudentLogs row(s) whose last report date was more than 14 days before now.");

        await TouchUnitsDatabaseDateAsync(cancellationToken).ConfigureAwait(false);
        if (await UpdatesListImporter.TryApplyNearbyAsync(_store, parsed.SourcePath, log, cancellationToken).ConfigureAwait(false))
        {
            // SQL-export Updates.csv wins so Student Units shows V3.2's DatabaseUpdateDate, not the clock.
        }
        log.Add("Updates.DatabaseUpdateDate was set to today's date.");

        var ops = stagingPlan.ChangeCount + logsAdded + logsUpdated + resetCount;
        var duration = DateTime.UtcNow - started;
        return new ImportResult
        {
            Succeeded = true,
            Message = "Unit Report import finished.",
            RowsRead = parsed.RowsRead,
            RowsKept = parsed.RowsKept,
            RowsSkipped = parsed.RowsSkipped,
            SkipReasons = parsed.SkipReasons,
            DistinctStudents = parsed.DistinctStudents,
            DistinctBlocks = parsed.DistinctBlocks,
            StudentsWithUnitFlags = unitsByStudent.Count,
            Added = stagingPlan.ToAdd.Count + logsAdded,
            Updated = stagingPlan.ToUpdate.Count + logsUpdated,
            Deleted = stagingPlan.ToDelete.Count,
            Unchanged = stagingPlan.Unchanged + logsUnchanged,
            Duration = duration,
            SharePointEstimate = ListSynchronizer.EstimateSharePointDuration(ops),
            Log = log,
            KeptRows = parsed.KeptRows
        };
    }

    /// <summary>
    /// test18: ticks for units that belong to other qualifications (not one of the 29 UEE30820 StudentLogs columns)
    /// go to SAR_StudentUnitFlags. Nothing happens when only UEE30820 is set up, so UEE30820 imports match test17.
    /// </summary>
    private async Task<string?> ApplyExtraUnitFlagsAsync(
        IReadOnlyDictionary<string, HashSet<string>> unitsByStudent,
        CancellationToken cancellationToken)
    {
        var qualifications = await QualificationStore.LoadAllAsync(_store, cancellationToken).ConfigureAwait(false);
        var extraCodes = Qualifications.ExtraUnitCodes(qualifications);
        if (extraCodes.Count == 0) return null;

        await QualificationStore.EnsureListAsync(_store, SharePointSchema.StudentUnitFlags, cancellationToken).ConfigureAwait(false);
        var rows = await _store.GetItemsAsync(SharePointSchema.StudentUnitFlags, cancellationToken).ConfigureAwait(false);
        var bySid = new Dictionary<string, IReadOnlyDictionary<string, object?>>(StringComparer.OrdinalIgnoreCase);
        foreach (var row in rows)
        {
            var sid = StudentId.Normalize(Get(row, "Student ID"));
            if (sid.Length > 0 && !bySid.ContainsKey(sid)) bySid[sid] = row;
        }

        var toAdd = new List<IReadOnlyDictionary<string, object?>>();
        var toUpdate = new List<(object Id, IReadOnlyDictionary<string, object?> Fields)>();
        foreach (var pair in unitsByStudent)
        {
            cancellationToken.ThrowIfCancellationRequested();
            bySid.TryGetValue(pair.Key, out var existing);
            var current = StudentUnitFlagsStore.Parse(existing is null ? null : StudentUnitFlagsStore.Text(existing, StudentUnitFlagsStore.FlagsField));
            var next = new Dictionary<string, bool>(current, StringComparer.OrdinalIgnoreCase);
            foreach (var code in extraCodes)
                next[code] = pair.Value.Contains(code);
            if (existing is null && !next.Values.Any(v => v)) continue;
            var json = StudentUnitFlagsStore.Serialize(next);
            if (existing is not null && string.Equals(json, StudentUnitFlagsStore.Serialize(current), StringComparison.Ordinal)) continue;
            var fields = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
            {
                ["Title"] = pair.Key,
                ["Student ID"] = pair.Key,
                [StudentUnitFlagsStore.FlagsField] = json
            };
            if (existing is not null && existing.TryGetValue("ID", out var id) && id is not null)
                toUpdate.Add((id, fields));
            else
                toAdd.Add(fields);
        }
        if (toUpdate.Count > 0)
            await _store.UpdateItemsAsync(SharePointSchema.StudentUnitFlags, toUpdate, cancellationToken).ConfigureAwait(false);
        if (toAdd.Count > 0)
            await _store.AddItemsAsync(SharePointSchema.StudentUnitFlags, toAdd, cancellationToken).ConfigureAwait(false);
        return $"Other-qualification unit ticks: {toAdd.Count} added, {toUpdate.Count} updated ({extraCodes.Count} unit code(s) outside UEE30820).";
    }

    public static int DetectHeaderRow(IReadOnlyList<IReadOnlyList<object?>> rows)
    {
        var scanTo = Math.Min(rows.Count, 10);
        for (var i = 0; i < scanTo; i++)
        {
            var map = WorkbookReader.MapHeaderRow(rows[i]);
            var cells = new HashSet<string>(map.Keys, StringComparer.OrdinalIgnoreCase);
            if (cells.Contains("BlkGrp Block Group Code") && cells.Contains("Study Package Code"))
                return i;
            if (cells.Contains("Study Package Code") && cells.Contains("Student ID") &&
                cells.Contains("Grade Code") && cells.Contains("Student Study Package Status"))
                return i;
        }
        return -1;
    }

    /// <summary>Port of v3.2 CsvStudentUnitsFilter.RowQualifiesForStudentUnitsUpload.</summary>
    public static bool RowQualifies(IReadOnlyDictionary<string, object?> row)
    {
        var g = CellTrim(row, "Grade Code");
        var s = CellTrim(row, "Student Study Package Status");
        if (g.Equals("CBC", StringComparison.OrdinalIgnoreCase) ||
            g.Equals("PP", StringComparison.OrdinalIgnoreCase) ||
            g.Equals("GC", StringComparison.OrdinalIgnoreCase))
            return true;
        if (s.Equals("Credited", StringComparison.OrdinalIgnoreCase) ||
            s.Equals("Passed", StringComparison.OrdinalIgnoreCase) ||
            s.Equals("Exempt", StringComparison.OrdinalIgnoreCase))
            return true;
        if (s.Equals("Enrolled", StringComparison.OrdinalIgnoreCase) && g.Equals("CBC", StringComparison.OrdinalIgnoreCase))
            return true;
        return false;
    }

    /// <summary>Port of v3.2 CsvStudentUnitsFilter.UploadRowPriority. Higher wins; ties keep the earlier row.</summary>
    public static int UploadRowPriority(IReadOnlyDictionary<string, object?> row)
    {
        var g = CellTrim(row, "Grade Code");
        var s = CellTrim(row, "Student Study Package Status");
        if (s.Equals("Exempt", StringComparison.OrdinalIgnoreCase)) return 300;
        if (s.Equals("Passed", StringComparison.OrdinalIgnoreCase)) return 250;
        if (s.Equals("Credited", StringComparison.OrdinalIgnoreCase)) return 200;
        if (s.Equals("Enrolled", StringComparison.OrdinalIgnoreCase) && g.Equals("CBC", StringComparison.OrdinalIgnoreCase)) return 150;
        if (s.Equals("Planned", StringComparison.OrdinalIgnoreCase) &&
            (g.Equals("CBC", StringComparison.OrdinalIgnoreCase) ||
             g.Equals("PP", StringComparison.OrdinalIgnoreCase) ||
             g.Equals("GC", StringComparison.OrdinalIgnoreCase)))
            return 45;
        if (g.Equals("CBC", StringComparison.OrdinalIgnoreCase) ||
            g.Equals("PP", StringComparison.OrdinalIgnoreCase) ||
            g.Equals("GC", StringComparison.OrdinalIgnoreCase))
            return 100;
        return 0;
    }

    public static string NormalizeUnitCode(string? code)
    {
        var value = (code ?? "").Trim();
        if (value.Equals("UEEL0039", StringComparison.OrdinalIgnoreCase))
            return "UEEEL0039";
        return value;
    }

    public async Task<int> ResetApptrainDataAsync(CancellationToken cancellationToken = default)
        => await ResetApptrainDataAsync(existingLogs: null, cancellationToken).ConfigureAwait(false);

    public async Task<int> ResetApptrainDataAsync(
        IReadOnlyList<IReadOnlyDictionary<string, object?>>? existingLogs,
        CancellationToken cancellationToken = default)
    {
        // v3.2: LastStudentReportDate < DATEADD(day, -14, GETDATE()). Does not match NULL.
        var cutoff = DateTime.Now.AddDays(-14);
        var items = existingLogs ?? await _store.GetItemsAsync(SharePointSchema.StudentLogs, cancellationToken).ConfigureAwait(false);
        var updates = new List<(object Id, IReadOnlyDictionary<string, object?> Fields)>();
        foreach (var row in items)
        {
            if (!TryGetDate(row, "LastStudentReportDate", out var date) || date >= cutoff)
                continue;
            row.TryGetValue("ID", out var id);
            if (id is null) continue;
            updates.Add((id, new Dictionary<string, object?>
            {
                ["LastStudentReportDate"] = null,
                ["Apptrain-Studentbeenemailed"] = null,
                ["AppTrain-Haveyourangstudents"] = null,
                ["Apptrain-OtherFormofcontact"] = null,
                ["AppTrain-OtherText"] = ""
            }));
        }
        if (updates.Count > 0)
            await _store.UpdateItemsAsync(SharePointSchema.StudentLogs, updates, cancellationToken).ConfigureAwait(false);
        return updates.Count;
    }

    private async Task TouchUnitsDatabaseDateAsync(CancellationToken cancellationToken)
    {
        if (!await _store.ExistsAsync(SharePointSchema.Updates, cancellationToken).ConfigureAwait(false))
            return;
        var items = await _store.GetItemsAsync(SharePointSchema.Updates, cancellationToken).ConfigureAwait(false);
        var today = DateTime.Today;
        if (items.Count == 0)
        {
            await _store.AddItemsAsync(
                SharePointSchema.Updates,
                new[] { new Dictionary<string, object?> { ["Title"] = "Updates", ["DatabaseUpdateDate"] = today } },
                cancellationToken).ConfigureAwait(false);
            return;
        }
        items[0].TryGetValue("ID", out var id);
        await _store.UpdateItemFieldsAsync(
            SharePointSchema.Updates,
            id ?? 1,
            new Dictionary<string, object?> { ["DatabaseUpdateDate"] = today },
            cancellationToken).ConfigureAwait(false);
    }

    private static Dictionary<string, object?> RowToDictionary(IReadOnlyList<object?> raw, Dictionary<string, int> headerMap)
    {
        var row = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        foreach (var pair in headerMap)
        {
            var value = pair.Value < raw.Count ? raw[pair.Value] : null;
            row[pair.Key] = value;
        }
        return row;
    }

    private static string CellTrim(IReadOnlyDictionary<string, object?> row, string column)
    {
        if (!row.TryGetValue(column, out var value) || value is null) return "";
        var t = Convert.ToString(value, CultureInfo.InvariantCulture)?.Trim() ?? "";
        return StudentId.StripBom(t).Trim();
    }

    private static bool TryGetDate(IReadOnlyDictionary<string, object?> row, string key, out DateTime date)
    {
        date = default;
        if (!row.TryGetValue(key, out var value) || value is null) return false;
        if (value is DateTime dt) { date = dt; return true; }
        if (value is DateTimeOffset dto) { date = dto.LocalDateTime; return true; }
        return DateTime.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture), out date);
    }

    private static bool IsBlank(object? value) =>
        value is null || (value is string s && string.IsNullOrWhiteSpace(s));

    private static object? Get(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) ? value : null;

    private static void Bump(Dictionary<string, int> skips, string reason) =>
        skips[reason] = skips.TryGetValue(reason, out var n) ? n + 1 : 1;

    private static ImportResult Fail(string message) => new()
    {
        Succeeded = false,
        Message = message,
        Log = new[] { message }
    };
}
