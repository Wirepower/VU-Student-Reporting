using System.Diagnostics;
using System.Net;
using System.Net.Http.Headers;

namespace VUSR.SharePoint.Core;

/// <summary>One active student to scan, with everything the single-student view would use for them.</summary>
public sealed record AttentionScanStudent(StudentProfile Profile, QualificationDefinition Qualification, IReadOnlyDictionary<string, bool> Ticks,
    string Teacher, string KnownUserId, string? EmailOverride);

/// <summary>Scan progress for the bar and the background indicator: "Checking 57 of 200, about 6 min left".</summary>
public sealed record AttentionScanProgress(int Done, int Total, string Current, TimeSpan? Left, bool SlowedDown, AttentionResult? Finished)
{
    public string Text => Done >= Total ? $"Checked {Total} of {Total}."
        : $"Checking {Done + 1} of {Total}" + (Left is { } l ? $", about {Math.Max(1, (int)Math.Ceiling(l.TotalMinutes))} min left" : "") + " (paced to Exemplar's limit)";
}

public sealed record AttentionScanOutcome(bool Ran, string Message, AttentionScanHistory? History, int Requests);

/// <summary>4.0.0 Profiling attention: paces the scan to Exemplar's limit. About 100 requests a minute until Exemplar sends X-RateLimit-Limit, then
/// 90% of the limit it sends (Frank, 6 Dec 2026 1:20pm: a 1,042 student scan took about 55 minutes at the fixed 100). When X-RateLimit-Remaining
/// is nearly used up it waits for X-RateLimit-Reset, and on HTTP 429 it waits for Retry-After (or a short back-off).</summary>
public sealed class ExemplarRateGate : IExemplarRequestGate
{
    /// <summary>Used until Exemplar sends X-RateLimit-Limit (its guide: about 100 a minute, maybe 300). The real limit is used once sent, less a
    /// safety margin (<see cref="Margin"/>), up to <see cref="MaxPerMinute"/>.</summary>
    public const int DefaultPerMinute = 100, MaxPerMinute = 600;
    /// <summary>Keep 10% under the limit Exemplar sends, and stop early when only this share of the window is left.</summary>
    public const double Margin = 0.9;
    public const int KeepSpare = 3;
    readonly object _lock = new();
    readonly Func<DateTimeOffset> _now;
    readonly Func<TimeSpan, CancellationToken, Task> _delay;
    DateTimeOffset _next = DateTimeOffset.MinValue;
    DateTimeOffset _pauseUntil = DateTimeOffset.MinValue;
    public int PerMinute { get; private set; } = DefaultPerMinute;
    public bool SlowedDown { get; private set; }
    /// <summary>The X-RateLimit-Limit Exemplar last sent, or null when it has sent none (then <see cref="DefaultPerMinute"/> is used).</summary>
    public int? Limit { get; private set; }
    public bool FromHeaders { get; private set; }
    public int Waited429 { get; private set; }

    public ExemplarRateGate(Func<DateTimeOffset>? now = null, Func<TimeSpan, CancellationToken, Task>? delay = null)
    {
        _now = now ?? (() => DateTimeOffset.UtcNow);
        _delay = delay ?? Task.Delay;
    }

    public async Task WaitAsync(CancellationToken cancellationToken)
    {
        TimeSpan wait;
        lock (_lock)
        {
            var now = _now();
            var start = _next > now ? _next : now;
            if (_pauseUntil > start) start = _pauseUntil;
            _next = start + TimeSpan.FromMinutes(1.0 / PerMinute);
            wait = start - now;
        }
        if (wait > TimeSpan.Zero) await _delay(wait, cancellationToken).ConfigureAwait(false);
    }

    public void Observe(HttpStatusCode status, HttpResponseHeaders headers)
    {
        lock (_lock)
        {
            if (Header(headers, "X-RateLimit-Limit") is { } limit && int.TryParse(limit, out var n) && n > 0)
            {
                Limit = n;
                PerMinute = Math.Clamp((int)Math.Floor(n * Margin), 1, MaxPerMinute);
                FromHeaders = true;
            }
            if (Header(headers, "X-RateLimit-Remaining") is { } rem && int.TryParse(rem, out var r) && r <= Math.Min(KeepSpare, Math.Max(0, (Limit ?? DefaultPerMinute) / 20))
                && Header(headers, "X-RateLimit-Reset") is { } reset && long.TryParse(reset, out var s))
            {
                // Reset is either seconds from now (small number) or a Unix time.
                var until = s > 1_000_000_000 ? DateTimeOffset.FromUnixTimeSeconds(s) : _now().AddSeconds(Math.Min(s, 300));
                if (until > _pauseUntil) _pauseUntil = until;
                SlowedDown = true;
            }
            if (status == (HttpStatusCode)429) { SlowedDown = true; Waited429++; }
        }
    }

    public TimeSpan BackOff(HttpResponseHeaders headers, int attempt)
    {
        var wait = headers.RetryAfter?.Delta
                   ?? (headers.RetryAfter?.Date is { } d ? d - _now() : (TimeSpan?)null)
                   ?? TimeSpan.FromSeconds(Math.Min(60, 5 * attempt));
        if (wait < TimeSpan.FromSeconds(1)) wait = TimeSpan.FromSeconds(1);
        if (wait > TimeSpan.FromMinutes(5)) wait = TimeSpan.FromMinutes(5);
        lock (_lock) { var until = _now() + wait; if (until > _pauseUntil) _pauseUntil = until; }
        return wait;
    }

    static string? Header(HttpResponseHeaders h, string name) => h.TryGetValues(name, out var v) ? v.FirstOrDefault() : null;
}

/// <summary>Time left for the progress bar (Frank, 6 Dec 2026 1:20pm: "about 54 min left" came from the slow fixed pace). The students still to
/// check times the requests each student has needed so far, at the rate the gate now allows (it rises as soon as Exemplar sends a higher
/// limit), or the measured time per student over the last few students when Exemplar's answers are the slower part. Without a gate
/// (SAMPLE) the measured time is used.</summary>
public static class AttentionScanEstimate
{
    public const int Window = 20;

    public static TimeSpan? Left(int done, int total, int requestsSoFar, TimeSpan? recentPerStudent, int? perMinute)
    {
        if (done <= 0) return null;
        if (total <= done) return TimeSpan.Zero;
        var left = total - done;
        TimeSpan? measured = recentPerStudent is { } r ? TimeSpan.FromTicks(r.Ticks * left) : null;
        if (perMinute is not int pm || pm <= 0 || requestsSoFar <= 0) return measured;
        var paced = TimeSpan.FromMinutes(left * (requestsSoFar / (double)done) / pm);
        return measured is { } m && m > paced ? m : paced;
    }

    /// <summary>Average time per student over the recent completion times (elapsed since the scan started), or null with fewer than two.</summary>
    public static TimeSpan? Recent(IReadOnlyList<TimeSpan> completions)
    {
        if (completions.Count < 2) return null;
        var n = Math.Min(Window, completions.Count);
        var first = completions[completions.Count - n]; var last = completions[^1];
        return TimeSpan.FromTicks((last - first).Ticks / (n - 1));
    }
}

/// <summary>4.0.0 Profiling attention (Frank, 6 Dec 2026 11:56am, EHA-72): checks every active student with the single-student lookup and
/// parsing code, up to 4 at a time, paced to Exemplar's limit. Each result is saved as soon as the student finishes. One scan at a time
/// across PCs (the store's lock). Read-only Exemplar calls only. One sign-in attempt, no retry loops; a failed sign-in stops the scan.</summary>
public sealed class ProfilingAttentionScanner
{
    public const int MaxConcurrent = 4;
    readonly ProfilingAttentionStore _store;
    readonly Func<AttentionScanStudent, CancellationToken, Task<ExemplarScanResult>> _check;

    public ProfilingAttentionScanner(ProfilingAttentionStore store, Func<AttentionScanStudent, CancellationToken, Task<ExemplarScanResult>> check)
    {
        _store = store;
        _check = check;
    }

    /// <summary>The real Exemplar check: one scan client per Exemplar qualification ID, all sharing one gate and the one cached token.</summary>
    public static Func<AttentionScanStudent, CancellationToken, Task<ExemplarScanResult>> ExemplarCheck(AppSettings settings, ExemplarRateGate gate, HttpMessageHandler? handler = null)
    {
        var clients = new Dictionary<string, ExemplarProfilingClient>(StringComparer.OrdinalIgnoreCase);
        ExemplarProfilingClient Client(QualificationDefinition q)
        {
            var copy = AppSettingsCopy.ForQualification(settings, q.ExemplarQualificationId);
            lock (clients)
            {
                var key = copy.ExemplarQualificationId ?? "";
                if (!clients.TryGetValue(key, out var c)) clients[key] = c = new ExemplarProfilingClient(copy, handler) { Gate = gate };
                return c;
            }
        }
        return (s, ct) => Client(s.Qualification).ScanStudentAsync(s.Profile.GivenName, s.Profile.FamilyName, s.EmailOverride ?? s.Profile.PersonalEmail,
            AuthorityToSitPrecheck.UnitCodes(s.Qualification), new ExemplarScanOptions { KnownUserId = s.KnownUserId }, s.Profile.StudentId, ct);
    }

    /// <summary>Unit titles as the Profiling Correspondence email shows them.</summary>
    public static Dictionary<string, string> Titles(QualificationDefinition q)
    {
        var titles = BuiltInDefaults.Units.ToDictionary(u => u.Code, u => u.Title, StringComparer.OrdinalIgnoreCase);
        foreach (var unit in q.Units)
            if (!q.IsUee30820 || !titles.ContainsKey(unit.Code)) titles[unit.Code] = unit.Title;
        return titles;
    }

    /// <summary>The active students (Agreement Status = Active), one each, test students left out, with the ticks the single-student view shows.</summary>
    public static async Task<IReadOnlyList<AttentionScanStudent>> ActiveStudentsAsync(ISiteStore store,
        Func<string, Task<IReadOnlyList<UnitTickOverride>>> overrides, Func<string, string> teacherOfGroup,
        IReadOnlyDictionary<string, AttentionResult> saved, CancellationToken ct = default, Func<string, bool>? detailsFor = null)
    {
        var roster = new TeacherRoster(store);
        await roster.ReloadAsync(ct).ConfigureAwait(false);
        var quals = new Dictionary<string, QualificationDefinition>(StringComparer.OrdinalIgnoreCase);
        var list = new List<AttentionScanStudent>();
        foreach (var id in roster.AgreementRows().Where(a => string.Equals(a.AgreementStatus?.Trim(), ProfilingAttention.ActiveStatus, StringComparison.OrdinalIgnoreCase))
                     .Select(a => StudentId.Normalize(a.StudentId)).Where(i => i.Length > 0).Distinct(StringComparer.Ordinal))
        {
            ct.ThrowIfCancellationRequested();
            var p = roster.GetProfile(id);
            if (!ProfilingAttention.IsActive(p) || TestStudentExclusion.Excluded(p!.StudentId, p.BlockGroupCode)) continue;
            var course = p.Course ?? "";
            if (!quals.TryGetValue(course, out var q))
            {
                try { q = (await QualificationStore.ResolveAsync(store, p.Course, ct).ConfigureAwait(false)).Qualification; }
                catch (Exception ex) when (ex is not OperationCanceledException) { q = Qualifications.Uee30820; }
                quals[course] = q;
            }
            // 4.0.0 rolling scan: a student who is not in today's slice is only counted as active (no tick or email reads for them).
            if (detailsFor is not null && !detailsFor(id))
            {
                list.Add(new AttentionScanStudent(p, q, new Dictionary<string, bool>(), "", saved.TryGetValue(id, out var k) ? k.ExemplarUserId : "", null));
                continue;
            }
            IReadOnlyList<UnitTickOverride> own;
            try { own = await overrides(id).ConfigureAwait(false); } catch (Exception ex) when (ex is not OperationCanceledException) { own = []; }
            string? email = null;
            try { email = await ExemplarOverrides.GetAsync(store, id).ConfigureAwait(false); } catch (Exception ex) when (ex is not OperationCanceledException) { }
            list.Add(new AttentionScanStudent(p, q, ProfilingAttention.WindowTicks(p.UnitFlags, q, own), teacherOfGroup(p.BlockGroupCode),
                saved.TryGetValue(id, out var s) ? s.ExemplarUserId : "", email));
        }
        return list;
    }

    /// <summary>4.0.0 rolling scan: the active student IDs only (Agreement Status = Active, test students left out), read from the roster with no
    /// other store reads and no Exemplar calls. The same students <see cref="ActiveStudentsAsync"/> returns.</summary>
    public static async Task<IReadOnlyList<string>> ActiveIdsAsync(ISiteStore store, CancellationToken ct = default)
    {
        var roster = new TeacherRoster(store);
        await roster.ReloadAsync(ct).ConfigureAwait(false);
        var list = new List<string>();
        foreach (var id in roster.AgreementRows().Where(a => string.Equals(a.AgreementStatus?.Trim(), ProfilingAttention.ActiveStatus, StringComparison.OrdinalIgnoreCase))
                     .Select(a => StudentId.Normalize(a.StudentId)).Where(i => i.Length > 0).Distinct(StringComparer.Ordinal))
        {
            var p = roster.GetProfile(id);
            if (!ProfilingAttention.IsActive(p) || TestStudentExclusion.Excluded(p!.StudentId, p.BlockGroupCode)) continue;
            list.Add(id);
        }
        return list;
    }

    /// <summary>Builds one student's result from the scan answer (the same figures the Student Unit Report shows).</summary>
    public static AttentionResult ToResult(AttentionScanStudent s, ExemplarScanResult? scan, string error, Guid scanId, DateTimeOffset nowUtc)
    {
        var p = s.Profile;
        var ok = scan is { Lookup.IsSuccessful: true, Progress.IsSuccessful: true };
        var titles = Titles(s.Qualification);
        var units = s.Ticks.Keys.Select(code =>
        {
            UnitProfilingScores? sc = null;
            if (ok) scan!.Progress.Units.TryGetValue(code, out sc);
            titles.TryGetValue(code, out var title);
            return new AttentionUnit(code, title ?? "", sc?.Experience, sc?.Demonstration, s.Ticks.TryGetValue(code, out var on) && on);
        }).ToList();
        var why = ok ? "" : error.Length > 0 ? error
            : scan is null ? "Exemplar did not answer."
            : scan.Lookup.StatusText == "Student not found" ? "Student not found in Exemplar."
            : !scan.Lookup.IsSuccessful ? "Exemplar did not respond (" + ExemplarLog.Sanitize(scan.Lookup.StatusText) + ")."
            : "The unit figures could not be loaded.";
        return new AttentionResult
        {
            StudentId = p.StudentId, GivenName = p.GivenName, FamilyName = p.FamilyName, BlockGroup = p.BlockGroupCode, Teacher = s.Teacher,
            Employer = p.EmployerName, EmployerContact = (p.EmployerGivenName + " " + p.EmployerSurname).Trim(), EmployerEmail = p.EmployerEmail,
            StudentEmail = p.PersonalEmail, Qualification = s.Qualification.Code, Checked = ok, Error = why,
            ExemplarStatus = ok ? ExemplarStatus.Display(scan!.Progress.QualificationStatus) : "",
            MissingWeeks = ok ? scan!.Lookup.MissingWeeks : null, Units = units, CheckedUtc = nowUtc,
            ExemplarUserId = scan?.Lookup.UserId ?? s.KnownUserId, TriggerUnitTicked = LeaGating.Below85LabelUnitsTicked(s.Ticks, s.Qualification),
            ScanId = scanId, Requests = scan?.Requests ?? 0,
        };
    }

    /// <summary>Link Exemplar email: rechecks one student now with the same check, inside the scan lock and the pacing. Saves the result and
    /// adds no scan history row (it is not a scan). The student must be active.</summary>
    public async Task<(string Message, AttentionResult? Result)> RecheckOneAsync(IReadOnlyList<AttentionScanStudent> active, string studentId, string by, string machine,
        ExemplarRateGate? gate, CancellationToken ct)
    {
        _ = gate;
        var id = StudentId.Normalize(studentId);
        var s = active.FirstOrDefault(a => StudentId.Normalize(a.Profile.StudentId) == id);
        if (s is null) return ("The email is saved. The student is not active (Agreement Status), so they were not rechecked.", null);
        var mine = new AttentionScanLock { Token = Guid.NewGuid().ToString("N"), Machine = machine, By = by, StartedUtc = DateTimeOffset.UtcNow, HeartbeatUtc = DateTimeOffset.UtcNow };
        var (got, other) = await _store.TryLockAsync(mine, ct).ConfigureAwait(false);
        if (!got) return (ProfilingAttentionLink.Saved + " " + (other is null ? "Another scan has just started, so the student was not rechecked now." : ProfilingAttention.LockMessage(other)), null);
        try
        {
            ExemplarScanResult? answer = null; var error = "";
            try { answer = await _check(s, ct).ConfigureAwait(false); }
            catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
            catch (Exception ex) { error = "Exemplar did not respond (" + ex.GetType().Name + ")."; }
            if (answer is { Lookup.IsConfigured: false })
                return ("The email is saved, but Exemplar is not signed in, so the student was not rechecked. Check the Exemplar login in Settings.", null);
            var result = ToResult(s, answer, error, Guid.NewGuid(), DateTimeOffset.UtcNow);
            await _store.SaveResultAsync(result, CancellationToken.None).ConfigureAwait(false);
            await ApplyReviewsSafeAsync([result]).ConfigureAwait(false);
            var what = !result.Checked ? $"{ProfilingAttention.GreyLabel}: {result.Error}"
                : result.OnList ? ProfilingAttention.PriorityText(result.Priority) + "." : "Not on the list now.";
            return ($"Saved and rechecked {result.Name} ({result.StudentId}). {what}", result);
        }
        finally
        {
            try { await _store.ReleaseAsync(mine, CancellationToken.None).ConfigureAwait(false); }
            catch (Exception ex) { LeaLog.Write("Profiling attention lock release failed: " + ex.GetType().Name); }
        }
    }

    /// <summary>Today in this PC's time zone. Tests can set it.</summary>
    public Func<DateOnly> Today { get; init; } = () => DateOnly.FromDateTime(DateTime.Now);

    async Task ApplyReviewsSafeAsync(IReadOnlyList<AttentionResult> fresh)
    {
        try { await _store.ApplyReviewsAsync(fresh, Today(), CancellationToken.None).ConfigureAwait(false); }
        catch (Exception ex) { LeaLog.Write("Profiling exception review re-check not saved: " + ex.GetType().Name); }
    }

    /// <summary>Runs one scan: takes the lock, checks each student (up to 4 at a time), saves each result as it finishes, then saves the scan
    /// history and releases the lock. Cancel keeps what was saved. <paramref name="failedOnly"/> rechecks only the saved Couldn't check students.</summary>
    public async Task<AttentionScanOutcome> RunAsync(IReadOnlyList<AttentionScanStudent> active, string by, string machine, bool automatic, bool failedOnly,
        IProgress<AttentionScanProgress>? progress, ExemplarRateGate? gate, Func<Task<bool>>? signIn, CancellationToken ct, IReadOnlyCollection<string>? only = null)
    {
        var mine = new AttentionScanLock { Token = Guid.NewGuid().ToString("N"), Machine = machine, By = by, StartedUtc = DateTimeOffset.UtcNow, HeartbeatUtc = DateTimeOffset.UtcNow };
        var (got, other) = await _store.TryLockAsync(mine, ct).ConfigureAwait(false);
        if (!got) return new AttentionScanOutcome(false, other is null ? "Another scan has just started. Nothing was started here." : ProfilingAttention.LockMessage(other), null, 0);
        var scanId = Guid.NewGuid();
        var started = DateTimeOffset.UtcNow;
        var requests = 0;
        var cancelled = false;
        string stopped = "";
        try
        {
            var (savedList, _, _, _) = await _store.LoadAsync(ct).ConfigureAwait(false);
            var saved = savedList.ToDictionary(r => StudentId.Normalize(r.StudentId), StringComparer.Ordinal);
            var pick = only?.Select(StudentId.Normalize).ToHashSet(StringComparer.Ordinal);
            var todo = failedOnly ? active.Where(s => saved.TryGetValue(StudentId.Normalize(s.Profile.StudentId), out var r) && !r.Checked && !r.Removed).ToList()
                : pick is not null ? active.Where(s => pick.Contains(StudentId.Normalize(s.Profile.StudentId))).ToList()
                : active.ToList();
            if (todo.Count == 0)
                return new AttentionScanOutcome(false, failedOnly ? "No students are marked Couldn't check. Nothing to rescan."
                    : pick is not null ? "Rolling scan: every active student is up to date for this cycle. Nothing was checked today."
                    : "No active students were found (Agreement Status = Active).", null, 0);
            // One sign-in attempt before any student. A failed sign-in stops here: nothing is marked and nothing is retried.
            if (signIn is not null && !await signIn().ConfigureAwait(false))
                return new AttentionScanOutcome(false, "Exemplar sign-in did not work, so nothing was checked. Check the Exemplar login in Settings, then try again.", null, 0);

            using var stop = CancellationTokenSource.CreateLinkedTokenSource(ct);
            var done = 0;
            var watch = Stopwatch.StartNew();
            var merged = new Dictionary<string, AttentionResult>(saved, StringComparer.Ordinal);
            var gateLock = new object();
            var times = new List<TimeSpan>();
            progress?.Report(new AttentionScanProgress(0, todo.Count, todo[0].Profile.StudentId, null, false, null));
            try
            {
                await Parallel.ForEachAsync(todo, new ParallelOptions { MaxDegreeOfParallelism = MaxConcurrent, CancellationToken = stop.Token }, async (s, token) =>
                {
                    ExemplarScanResult? answer = null; var error = "";
                    try { answer = await _check(s, token).ConfigureAwait(false); }
                    catch (OperationCanceledException) when (token.IsCancellationRequested) { throw; }
                    catch (Exception ex) { error = "Exemplar did not respond (" + ex.GetType().Name + ")."; }
                    if (answer is { Lookup.IsConfigured: false })
                    {
                        // Signed out part way: stop rather than retry, and keep what was saved.
                        stopped = "Exemplar stopped accepting the sign-in part way through, so the scan stopped. Results already checked were kept.";
                        stop.Cancel();
                        return;
                    }
                    var result = ToResult(s, answer, error, scanId, DateTimeOffset.UtcNow);
                    await _store.SaveResultAsync(result, CancellationToken.None).ConfigureAwait(false);
                    int n;
                    lock (gateLock)
                    {
                        merged[StudentId.Normalize(result.StudentId)] = result;
                        requests += result.Requests;
                        n = ++done;
                    }
                    if (n % 10 == 0) await _store.HeartbeatAsync(mine, CancellationToken.None).ConfigureAwait(false);
                    int sent; TimeSpan? recent;
                    lock (gateLock) { sent = requests; times.Add(watch.Elapsed); recent = AttentionScanEstimate.Recent(times); }
                    var left = AttentionScanEstimate.Left(n, todo.Count, sent, recent, gate?.PerMinute);
                    progress?.Report(new AttentionScanProgress(n, todo.Count, s.Profile.StudentId, left, gate?.SlowedDown ?? false, result));
                }).ConfigureAwait(false);
            }
            catch (OperationCanceledException) { cancelled = true; }

            // A completed full scan leaves students who are no longer active off the list (kept, marked Removed).
            if (!cancelled && !failedOnly)
            {
                var activeIds = active.Select(a => StudentId.Normalize(a.Profile.StudentId)).ToHashSet(StringComparer.Ordinal);
                foreach (var (id, r) in merged.ToList())
                    if (!activeIds.Contains(id) && !r.Removed)
                    {
                        var gone = r with { Removed = true };
                        merged[id] = gone;
                        await _store.SaveResultAsync(gone, CancellationToken.None).ConfigureAwait(false);
                    }
            }
            // The review-date re-check (approved 7:45pm): students whose review date has passed are cleared or go back on the list from this scan.
            await ApplyReviewsSafeAsync(merged.Values.Where(r => r.ScanId == scanId).ToList()).ConfigureAwait(false);
            // Totals and history leave out students whose exception is in force, the same as the page and teachers.
            IReadOnlySet<string> inForce = new HashSet<string>();
            try { inForce = ProfilingExceptions.InForceIds(await _store.LoadExceptionsAsync(CancellationToken.None).ConfigureAwait(false), Today()); }
            catch (Exception ex) { LeaLog.Write("Profiling exceptions not read for the totals: " + ex.GetType().Name); }
            var totals = ProfilingAttention.Totals(ProfilingExceptions.WithoutInForce(merged.Values, inForce));
            var history = new AttentionScanHistory
            {
                ScanId = scanId, StartedUtc = started, FinishedUtc = DateTimeOffset.UtcNow, By = by, Machine = machine, Automatic = automatic, FailedOnly = failedOnly,
                Cancelled = cancelled, Checked = totals.Checked, OnList = totals.OnList, Red = totals.Red, Amber = totals.Amber, CouldntCheck = totals.CouldntCheck, Requests = requests,
                Scanned = done, Rolling = pick is not null,
            };
            // Scan history is saved per completed scan (a cancelled scan keeps its student results but adds no history row).
            if (!cancelled) await _store.SaveHistoryAsync(history, CancellationToken.None).ConfigureAwait(false);
            var msg = stopped.Length > 0 ? stopped
                : cancelled ? $"Scan cancelled after {done} of {todo.Count} students. The students already checked were kept."
                : (pick is not null ? "Rolling scan: c" : "C") + $"hecked {todo.Count} student{(todo.Count == 1 ? "" : "s")}: {totals.Red} red, {totals.Amber} amber, {totals.CouldntCheck} couldn't check" + (pick is not null ? " on the whole list." : ".");
            return new AttentionScanOutcome(true, msg, cancelled ? null : history, requests);
        }
        finally
        {
            try { await _store.ReleaseAsync(mine, CancellationToken.None).ConfigureAwait(false); }
            catch (Exception ex) { LeaLog.Write("Profiling attention lock release failed: " + ex.GetType().Name); }
        }
    }
}
