using System.Globalization;

namespace VUSR.SharePoint.Core;

public sealed class AgreementsImporter
{
    public const int HeaderScanRows = 31;

    private readonly ISiteStore _store;

    /// <summary>Calendar day used for the drop-off date and the 12-month check. Tests set it.</summary>
    public Func<DateTime> Today { get; set; } = () => DateTime.Today;

    public AgreementsImporter(ISiteStore store) => _store = store;

    public ImportResult Preview(string path) => Parse(path);

    public async Task<ImportResult> ImportAsync(
        string path,
        IProgress<ProvisionProgress>? progress = null,
        CancellationToken cancellationToken = default)
    {
        var parsed = Parse(path);
        if (!parsed.Succeeded) return parsed;
        return await ApplyAsync(parsed.KeptRows, parsed, progress, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Applies an already-parsed roster (used by tests to prove deletes without rewriting sample files).</summary>
    public async Task<ImportResult> ApplyAsync(
        IReadOnlyList<IReadOnlyDictionary<string, object?>> keptRows,
        ImportResult? parseResult = null,
        IProgress<ProvisionProgress>? progress = null,
        CancellationToken cancellationToken = default)
    {
        var started = DateTime.UtcNow;
        var log = new List<string>();
        if (parseResult is not null) log.AddRange(parseResult.Log);

        if (!await _store.ExistsAsync(SharePointSchema.AgreementsDetails, cancellationToken).ConfigureAwait(false))
            throw new InvalidOperationException("SAR_AgreementsDetails does not exist. Run Check / Set up SharePoint first.");

        // Workbook columns only. The drop-off date is not in the file, so it must not look like a roster change.
        var compareKeys = AgreementsHeaderMap.FriendlyRequired;
        var existing = await _store.GetItemsAsync(SharePointSchema.AgreementsDetails, cancellationToken).ConfigureAwait(false);
        var plan = ListSynchronizer.PlanByKey(
            existing,
            keptRows,
            row => StudentId.Normalize(Get(row, "Student ID")),
            compareKeys);

        // Never delete the built-in test student, even if a file omitted it.
        var protectedIds = existing
            .Where(FrankTestStudent.RowIsTestStudent)
            .Select(r => r.TryGetValue("ID", out var id) ? id : null)
            .Where(id => id is not null)
            .ToHashSet();
        if (protectedIds.Count > 0)
            plan.ToDelete.RemoveAll(id => protectedIds.Contains(id));

        var retentionWrites = await PlanRetentionAsync(existing, keptRows, plan, cancellationToken).ConfigureAwait(false);

        progress?.Report(new ProvisionProgress("Writing AgreementsDetails…", 0, Math.Max(plan.ChangeCount, 1)));
        await ListSynchronizer.ApplyAsync(_store, SharePointSchema.AgreementsDetails, plan, progress, cancellationToken).ConfigureAwait(false);
        if (retentionWrites.Count > 0)
            await _store.UpdateItemsAsync(SharePointSchema.AgreementsDetails, retentionWrites, cancellationToken).ConfigureAwait(false);

        await TouchStudentDatabaseDateAsync(cancellationToken).ConfigureAwait(false);
        log.Add("Updates.StudentDatabaseDate was set to now.");
        if (await UpdatesListImporter.TryApplyNearbyAsync(_store, parseResult?.SourcePath, log, cancellationToken).ConfigureAwait(false))
        {
            // SQL-export Updates.csv wins so Teacher Home shows V3.2's StudentDatabaseDate, not the clock.
        }

        var duration = DateTime.UtcNow - started;
        var message = plan.ChangeCount == 0
            ? "Agreements import finished. No roster changes."
            : "Agreements import finished.";

        return new ImportResult
        {
            Succeeded = true,
            Message = message,
            RowsRead = parseResult?.RowsRead ?? keptRows.Count,
            RowsKept = keptRows.Count,
            RowsSkipped = parseResult?.RowsSkipped ?? 0,
            SkipReasons = parseResult?.SkipReasons ?? new Dictionary<string, int>(),
            DistinctStudents = keptRows.Select(r => StudentId.Normalize(Get(r, "Student ID"))).Where(s => s.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase).Count(),
            DistinctBlocks = keptRows.Select(r => Get(r, "Block Group Code")?.ToString() ?? "").Where(s => s.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase).Count(),
            Added = plan.ToAdd.Count,
            Updated = plan.ToUpdate.Count,
            Deleted = plan.ToDelete.Count,
            Unchanged = plan.Unchanged,
            FrankTestRowAdded = plan.ToAdd.Any(r => StudentId.Normalize(Get(r, "Student ID")) == "3635697"),
            Duration = duration,
            SharePointEstimate = ListSynchronizer.EstimateSharePointDuration(plan.ChangeCount),
            Log = log,
            KeptRows = keptRows,
            SourcePath = parseResult?.SourcePath
        };
    }

    public ImportResult Parse(string path)
    {
        var log = new List<string>();
        var skips = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var table = WorkbookReader.ReadFirstSheet(path);

        var headerIndex = DetectHeaderRow(table.Rows);
        if (headerIndex < 0)
        {
            return Fail("Could not detect the header row. Agreements files need an 'Agreements Monitoring' title and/or AGREEMENT_ID and STUDENT_ID (or Agreement ID and Student ID) in the first rows, plus Epsilon Start Date / EPSILON_START_DATE.");
        }

        var headerMapRaw = WorkbookReader.MapHeaderRow(table.Rows[headerIndex]);
        var friendlyToIndex = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (var pair in headerMapRaw)
        {
            var friendly = AgreementsHeaderMap.ToFriendly(pair.Key);
            if (friendly is null) continue;
            if (!friendlyToIndex.ContainsKey(friendly))
                friendlyToIndex[friendly] = pair.Value;
        }

        var missing = AgreementsHeaderMap.FriendlyRequired.Where(name => !friendlyToIndex.ContainsKey(name)).ToArray();
        if (missing.Length > 0)
        {
            return Fail("Required column(s) missing: " + string.Join(", ", missing) + ". The whole file was not imported.");
        }

        var types = AgreementsColumnTypes();
        var kept = new List<IReadOnlyDictionary<string, object?>>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var rowsRead = 0;

        for (var i = headerIndex + 1; i < table.Rows.Count; i++)
        {
            var rawRow = table.Rows[i];
            rowsRead++;
            Dictionary<string, object?>? normalized;
            string? typeError;
            try
            {
                normalized = NormalizeRow(rawRow, friendlyToIndex, types, out typeError);
            }
            catch (Exception ex)
            {
                return Fail($"Could not read data row {i + 1}: {ex.Message}");
            }

            if (typeError is not null)
                return Fail($"Data type mismatch in row {i + 1}: {typeError}. The whole file was not imported.");

            if (normalized is null)
            {
                Bump(skips, "empty rows");
                continue;
            }

            var sidKey = StudentIdKey(normalized["Student ID"]);
            if (string.IsNullOrWhiteSpace(sidKey))
            {
                Bump(skips, "missing Student ID");
                continue;
            }

            if (!seen.Add(sidKey))
            {
                Bump(skips, "duplicate Student ID (kept the first row)");
                continue;
            }

            kept.Add(normalized);
        }

        var frankAdded = EnsureFrankTestRow(kept, seen);

        log.Add($"Header row detected at row {headerIndex + 1}.");
        log.Add($"Kept {kept.Count} student row(s) after first-row-per-Student-ID collapse.");
        if (frankAdded) log.Add("The Frank Offer test row (block UEE30820_TEST) was added because it was not already in the file.");

        return new ImportResult
        {
            Succeeded = true,
            Message = "Agreements file was read successfully.",
            RowsRead = rowsRead,
            RowsKept = kept.Count,
            RowsSkipped = skips.Values.Sum(),
            SkipReasons = skips,
            DistinctStudents = kept.Select(r => StudentId.Normalize(Get(r, "Student ID"))).Distinct(StringComparer.OrdinalIgnoreCase).Count(),
            DistinctBlocks = kept.Select(r => Get(r, "Block Group Code")?.ToString() ?? "").Where(s => s.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase).Count(),
            FrankTestRowAdded = frankAdded,
            Log = log,
            KeptRows = kept,
            SourcePath = path
        };
    }

    /// <summary>
    /// Matches v3.2: last row in the first 31 rows that has either the raw trio
    /// AGREEMENT_ID / STUDENT_ID / EPSILON_START_DATE or the friendly trio.
    /// </summary>
    public static int DetectHeaderRow(IReadOnlyList<IReadOnlyList<object?>> rows)
    {
        var found = -1;
        var scanTo = Math.Min(rows.Count, HeaderScanRows);
        for (var i = 0; i < scanTo; i++)
        {
            var map = WorkbookReader.MapHeaderRow(rows[i]);
            var raw = Has(map, "AGREEMENT_ID") && Has(map, "STUDENT_ID") && Has(map, "EPSILON_START_DATE");
            var friendly = Has(map, "Agreement ID") && Has(map, "Student ID") && Has(map, "Epsilon Start Date");
            if (raw || friendly) found = i;
        }
        return found;
    }

    private static bool Has(Dictionary<string, int> map, string name) =>
        map.Keys.Any(k => string.Equals(k, name, StringComparison.OrdinalIgnoreCase));

    private static Dictionary<string, object?>? NormalizeRow(
        IReadOnlyList<object?> rawRow,
        Dictionary<string, int> friendlyToIndex,
        Dictionary<string, Type> types,
        out string? typeError)
    {
        typeError = null;
        var row = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        var any = false;
        foreach (var name in AgreementsHeaderMap.FriendlyRequired)
        {
            var index = friendlyToIndex[name];
            var raw = index < rawRow.Count ? rawRow[index] : null;
            if (!IsBlank(raw)) any = true;

            if (!TryNormalize(types[name], raw, name, out var value, out var error))
            {
                typeError = error;
                return null;
            }
            row[name] = value;
        }

        if (!any) return null;
        row["Student ID"] = StudentId.Normalize(row["Student ID"]);
        if (string.IsNullOrWhiteSpace(row["Student ID"] as string))
        {
            // Keep the row so the caller can skip it as missing Student ID after a blank/unparseable value.
        }
        row["Title"] = row["Student ID"];
        return row;
    }

    private static bool TryNormalize(Type expected, object? raw, string column, out object? value, out string? error)
    {
        error = null;
        value = null;
        if (IsBlank(raw))
        {
            value = null;
            return true;
        }

        if (expected == typeof(string))
        {
            if (raw is DateTime dt)
                value = dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            else if (raw is double d && column.Contains("Date", StringComparison.OrdinalIgnoreCase) && d > 0)
                value = DateTime.FromOADate(d).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            else
                value = Convert.ToString(raw, CultureInfo.InvariantCulture);
            return true;
        }

        if (expected == typeof(double))
        {
            if (raw is double or int or long or float or decimal)
            {
                value = Convert.ToDouble(raw, CultureInfo.InvariantCulture);
                return true;
            }
            if (raw is string s && TryCoerceNumber(s, out var n))
            {
                value = n;
                return true;
            }
            if (string.Equals(column, "Student Personal Mobile", StringComparison.OrdinalIgnoreCase))
            {
                value = null; // v3.2: unparseable mobile becomes NULL, import continues
                return true;
            }
            error = $"column '{column}' expected a number, got {raw!.GetType().Name}";
            return false;
        }

        if (expected == typeof(DateTime))
        {
            if (raw is DateTime date)
            {
                value = date;
                return true;
            }
            if (raw is double serial && serial > 0)
            {
                value = DateTime.FromOADate(serial);
                return true;
            }
            if (raw is string text &&
                (DateTime.TryParse(text, CultureInfo.CurrentCulture, DateTimeStyles.None, out var parsed) ||
                 DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out parsed)))
            {
                value = parsed;
                return true;
            }
            error = $"column '{column}' expected a date, got {raw!.GetType().Name}";
            return false;
        }

        value = raw;
        return true;
    }

    private static bool TryCoerceNumber(string raw, out double number)
    {
        number = 0;
        var t = raw.Trim();
        if (double.TryParse(t, NumberStyles.Any, CultureInfo.CurrentCulture, out number)) return true;
        if (double.TryParse(t, NumberStyles.Any, CultureInfo.InvariantCulture, out number)) return true;
        var digits = new string(t.Where(char.IsDigit).ToArray());
        if (digits.Length == 0) return false;
        if (digits.StartsWith("61", StringComparison.Ordinal) && digits.Length >= 11)
            digits = "0" + digits[2..];
        return double.TryParse(digits, NumberStyles.Any, CultureInfo.InvariantCulture, out number);
    }

    /// <summary>Values copied from v3.2 ExcelValidationModule.EnsureFrankTestRow. Unconditional if not already present.</summary>
    public static bool EnsureFrankTestRow(
        List<IReadOnlyDictionary<string, object?>> rows,
        HashSet<string> seenStudentIds)
    {
        foreach (var row in rows)
        {
            var sid = StudentId.Normalize(Get(row, "Student ID"));
            var block = Get(row, "Block Group Code")?.ToString();
            if (sid == "3635697" ||
                string.Equals(block, "UEE30820_TEST", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }
        }

        rows.Add(FrankTestStudent.CreateAgreementsRow());
        seenStudentIds.Add(FrankTestStudent.StudentIdValue);
        return true;
    }


    /// <summary>
    /// Students missing from the file are deleted, except a near-complete Certificate III student inside the 12-month window.
    /// A student who is back on the sheet has the drop-off date cleared.
    /// </summary>
    private async Task<List<(object Id, IReadOnlyDictionary<string, object?> Fields)>> PlanRetentionAsync(
        IReadOnlyList<IReadOnlyDictionary<string, object?>> existing,
        IReadOnlyList<IReadOnlyDictionary<string, object?>> keptRows,
        SyncPlan plan,
        CancellationToken cancellationToken)
    {
        var today = Today().Date;
        var incoming = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var row in keptRows)
        {
            var sid = StudentId.Normalize(Get(row, "Student ID"));
            if (sid.Length > 0) incoming.Add(sid);
        }

        var flags = await LoadUnitFlagsAsync(cancellationToken).ConfigureAwait(false);
        var qualifications = await QualificationStore.LoadAllAsync(_store, cancellationToken).ConfigureAwait(false);
        var deleting = new HashSet<string>(plan.ToDelete.Select(IdText), StringComparer.Ordinal);
        var writes = new List<(object Id, IReadOnlyDictionary<string, object?> Fields)>();

        foreach (var row in existing)
        {
            if (!row.TryGetValue("ID", out var itemId) || itemId is null) continue;
            var sid = StudentId.Normalize(Get(row, "Student ID"));
            if (sid.Length == 0) continue;

            if (incoming.Contains(sid))
            {
                if (AgreementsRetention.ReadDropOff(row) is not null)
                    writes.Add((itemId, AgreementsRetention.Fields(null)));
                continue;
            }

            var idText = IdText(itemId);
            if (!deleting.Contains(idText)) continue;

            flags.TryGetValue(sid, out var studentFlags);
            var qualification = AgreementsRetention.CertIIIQualification(row, qualifications);
            var decision = AgreementsRetention.Decide(row, studentFlags, today, qualification);
            if (!decision.Keep) continue;

            plan.ToDelete.RemoveAll(id => string.Equals(IdText(id), idText, StringComparison.Ordinal));
            deleting.Remove(idText);
            if (decision.Stamp is { } stamp)
                writes.Add((itemId, AgreementsRetention.Fields(stamp)));
        }

        return writes;
    }

    private async Task<Dictionary<string, Dictionary<string, bool>>> LoadUnitFlagsAsync(CancellationToken cancellationToken)
    {
        var map = new Dictionary<string, Dictionary<string, bool>>(StringComparer.OrdinalIgnoreCase);
        if (await _store.ExistsAsync(SharePointSchema.StudentLogs, cancellationToken).ConfigureAwait(false))
        {
            var rows = await _store.GetItemsAsync(SharePointSchema.StudentLogs, cancellationToken).ConfigureAwait(false);
            foreach (var row in rows)
            {
                var sid = StudentId.Normalize(Get(row, "Student ID"));
                if (sid.Length == 0 || map.ContainsKey(sid)) continue;
                map[sid] = CompletionRules.FlagsFromRow(row);
            }
        }

        // Units that are not StudentLogs columns (other Certificate III packages) live on SAR_StudentUnitFlags.
        if (await _store.ExistsAsync(SharePointSchema.StudentUnitFlags, cancellationToken).ConfigureAwait(false))
        {
            var rows = await _store.GetItemsAsync(SharePointSchema.StudentUnitFlags, cancellationToken).ConfigureAwait(false);
            foreach (var row in rows)
            {
                var sid = StudentId.Normalize(Get(row, "Student ID"));
                if (sid.Length == 0) continue;
                if (!map.TryGetValue(sid, out var flags))
                {
                    flags = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
                    map[sid] = flags;
                }
                foreach (var pair in StudentUnitFlagsStore.Parse(Get(row, StudentUnitFlagsStore.FlagsField)?.ToString()))
                    if (!flags.ContainsKey(pair.Key))
                        flags[pair.Key] = pair.Value;
            }
        }
        return map;
    }

    private static string IdText(object? id) => Convert.ToString(id, CultureInfo.InvariantCulture) ?? "";

    private async Task TouchStudentDatabaseDateAsync(CancellationToken cancellationToken)
    {
        if (!await _store.ExistsAsync(SharePointSchema.Updates, cancellationToken).ConfigureAwait(false))
            return;

        var items = await _store.GetItemsAsync(SharePointSchema.Updates, cancellationToken).ConfigureAwait(false);
        var now = DateTime.Now;
        if (items.Count == 0)
        {
            await _store.AddItemsAsync(
                SharePointSchema.Updates,
                new[] { new Dictionary<string, object?> { ["Title"] = "Updates", ["StudentDatabaseDate"] = now } },
                cancellationToken).ConfigureAwait(false);
            return;
        }

        items[0].TryGetValue("ID", out var id);
        await _store.UpdateItemFieldsAsync(
            SharePointSchema.Updates,
            id ?? 1,
            new Dictionary<string, object?> { ["StudentDatabaseDate"] = now },
            cancellationToken).ConfigureAwait(false);
    }

    private static Dictionary<string, Type> AgreementsColumnTypes() => new(StringComparer.OrdinalIgnoreCase)
    {
        ["Agreement ID"] = typeof(string),
        ["Student ID"] = typeof(string), // stored as text; parsed via StudentId.Normalize
        ["Student Given Name"] = typeof(string),
        ["Student Family Name"] = typeof(string),
        ["Epsilon Start Date"] = typeof(DateTime),
        ["Epsilon End Date"] = typeof(DateTime),
        ["Student Personal Email"] = typeof(string),
        ["Student Personal Mobile"] = typeof(double),
        ["Employer Surname"] = typeof(string),
        ["Employer Given Name"] = typeof(string),
        ["Employer Contact Phone"] = typeof(string),
        ["Employer Email"] = typeof(string),
        ["Agreement Category"] = typeof(string),
        ["Course"] = typeof(string),
        ["Course Title"] = typeof(string),
        ["Course Status"] = typeof(string),
        ["Course Location"] = typeof(string),
        ["Block Group Code"] = typeof(string),
        ["Agreement Status"] = typeof(string),
        ["Agreement Task"] = typeof(string),
        ["Employer Name"] = typeof(string),
        ["Employer ABN"] = typeof(string),
        ["School Name"] = typeof(string),
        ["School Email"] = typeof(string),
        ["Org Unit"] = typeof(string),
        ["Agreement Name"] = typeof(string),
        ["Agreement Type Code"] = typeof(string),
        ["Training Plan Generated"] = typeof(string),
        ["Signed Training Plan Uploaded"] = typeof(string),
        ["Units for Employer Sign off"] = typeof(string),
        ["Progress Report Generated"] = typeof(string),
        ["Signed Progress Report Uploaded"] = typeof(string),
        ["All Units Resulted?"] = typeof(string),
        ["All Units Verified?"] = typeof(string),
        ["Number Units Completed"] = typeof(double),
        ["Course Hours Completed"] = typeof(double),
        ["Any Sanctions"] = typeof(string),
        ["Completion Training Plan Generated"] = typeof(string),
        ["Signed Completion Training Plan Uploaded"] = typeof(string),
        ["Department Email"] = typeof(string),
        ["Student VU Email"] = typeof(string),
        ["Actual Start Date"] = typeof(DateTime),
        ["Actual End Date"] = typeof(DateTime),
        ["Age of Agreement"] = typeof(double),
        ["Apprenticeship Client ID"] = typeof(string)
    };

    // Student ID is stored as text. Parse numbers first so "9000002.0" becomes "9000002".
    // Override the type for Student ID in NormalizeRow:
    // We declared typeof(string) so TryNormalize will ToString. Need to normalize IDs.
    // Handle after NormalizeRow — actually fix in NormalizeRow loop.

    private static string StudentIdKey(object? raw)
    {
        var normalized = StudentId.Normalize(raw);
        return normalized;
    }

    private static bool IsBlank(object? value) =>
        value is null || (value is string s && string.IsNullOrWhiteSpace(s));

    private static void Bump(Dictionary<string, int> skips, string reason) =>
        skips[reason] = skips.TryGetValue(reason, out var n) ? n + 1 : 1;

    private static object? Get(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) ? value : null;

    private static ImportResult Fail(string message) => new()
    {
        Succeeded = false,
        Message = message,
        Log = new[] { message }
    };
}
