namespace VUSR.SharePoint.Core;

/// <summary>4.0.0 Profiling attention in the SAMPLE and Demo mode: fictional figures made from the student ID, so a scan shows red, amber and
/// grey rows without calling Exemplar. Never used with live data.</summary>
public static class ProfilingAttentionSample
{
    public static Func<AttentionScanStudent, CancellationToken, Task<ExemplarScanResult>> Check(TimeSpan? pause = null) => async (s, ct) =>
    {
        if (pause is { } p && p > TimeSpan.Zero) await Task.Delay(p, ct).ConfigureAwait(false);
        var seed = Math.Abs(StableHash(s.Profile.StudentId));
        if (seed % 11 == 0)
            return new ExemplarScanResult(new ExemplarProfileLookup { IsConfigured = true, StatusText = "Student not found" }, new ExemplarUnitProgress { IsConfigured = true }, 1, false);
        var units = new Dictionary<string, UnitProfilingScores>(StringComparer.OrdinalIgnoreCase);
        var i = 0;
        foreach (var code in s.Ticks.Keys)
        {
            var k = (seed / 7 + i * 13) % 10;
            units[code] = k switch
            {
                0 => new UnitProfilingScores(null, null),
                1 => new UnitProfilingScores(72, 80),
                2 => new UnitProfilingScores(88, 91),
                _ => new UnitProfilingScores(100, 100),
            };
            i++;
        }
        var lookup = new ExemplarProfileLookup { IsConfigured = true, IsSuccessful = true, StatusText = "Connected", UserId = "sample-" + s.Profile.StudentId, MissingWeeks = seed % 15 };
        return new ExemplarScanResult(lookup, new ExemplarUnitProgress { IsConfigured = true, IsSuccessful = true, UserId = lookup.UserId, Units = units, QualificationStatus = Status(seed) }, 3, false);
    };

    /// <summary>The SAMPLE and Demo start with a saved list (fictional figures), so the page, the totals and the teacher marker show something
    /// before anyone scans. Only when nothing is saved yet. Never used with live data.</summary>
    public static async Task SeedAsync(ISiteStore store, Func<string, string> teacherOfGroup, CancellationToken ct = default)
    {
        var target = new ProfilingAttentionStore(store);
        var (results, _, _, _) = await target.LoadAsync(ct).ConfigureAwait(false);
        // A SAMPLE list saved before Exemplar status existed is checked again once (fictional figures, never Exemplar), so the column has values.
        if (results.Count > 0 && !results.Any(r => r.Checked && r.ExemplarStatus == "")) { await SeedExceptionAsync(target, results, ct).ConfigureAwait(false); return; }
        var active = await ProfilingAttentionScanner.ActiveStudentsAsync(store, _ => Task.FromResult<IReadOnlyList<UnitTickOverride>>([]), teacherOfGroup,
            new Dictionary<string, AttentionResult>(), ct).ConfigureAwait(false);
        if (active.Count == 0) return;
        await new ProfilingAttentionScanner(target, Check()).RunAsync(active, "sample", "SAMPLE", automatic: false, failedOnly: false, null, null, null, ct).ConfigureAwait(false);
        var (after, _, _, _) = await target.LoadAsync(ct).ConfigureAwait(false);
        await SeedExceptionAsync(target, after, ct).ConfigureAwait(false);
    }

    /// <summary>Fictional statuses: mostly Active, some Completed, Withdrawn and Inactive.</summary>
    static string Status(int seed) => seed % 9 == 0 ? "WITHDRAWN" : seed % 13 == 0 ? "COMPLETED" : seed % 17 == 0 ? "INACTIVE" : "ACTIVE";

    /// <summary>SAMPLE and Demo start with one fictional exception (two reviews: one returned to the list, one in force), so the Exceptions tab,
    /// the Reviews count and View history show something. Only when there are no exception records yet. Never used with live data.</summary>
    static async Task SeedExceptionAsync(ProfilingAttentionStore target, IReadOnlyList<AttentionResult> results, CancellationToken ct)
    {
        if ((await target.LoadExceptionsAsync(ct).ConfigureAwait(false)).Count > 0) return;
        var pick = ProfilingAttention.Listed(results).FirstOrDefault(r => r.Priority == AttentionPriority.Red) ?? ProfilingAttention.Listed(results).FirstOrDefault();
        if (pick is null) return;
        var now = DateTimeOffset.UtcNow;
        var today = DateOnly.FromDateTime(DateTime.Now);
        var first = new ProfilingReview
        {
            WhenUtc = now.AddDays(-56), By = "Sample Manager", Reason = "Short delay for a new supervisor.", ReviewDate = today.AddDays(-28),
            Outcome = ProfilingExceptions.OutcomeReturned, EndedUtc = now.AddDays(-27),
        };
        var e = ProfilingExceptions.Create(new ProfilingException { StudentId = pick.StudentId, Name = pick.Name, History = [first] }, pick.StudentId, pick.Name,
            "Waiting on employer cards after a change of employer.", today.AddDays(84), "Sample Manager", now, today);
        if (e is not null) await target.SaveExceptionAsync(e, ct).ConfigureAwait(false);
    }

    static int StableHash(string s) { unchecked { var h = 17; foreach (var c in s ?? "") h = h * 31 + c; return h == int.MinValue ? 0 : h; } }
}
