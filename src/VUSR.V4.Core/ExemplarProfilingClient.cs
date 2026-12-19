using System.Net;
using System.Net.Http.Headers;
using System.Text.Json;

namespace VUSR.SharePoint.Core;

public sealed class ExemplarProfileLookup
{
    public bool IsConfigured { get; init; }
    public bool IsSuccessful { get; init; }
    public string StatusText { get; init; } = "";
    public string DetailText { get; init; } = "";
    public string? UserId { get; init; }
    public string? MatchedEmail { get; init; }
    public int? TotalCards { get; init; }
    public int? CompletedCards { get; init; }
    public int? PendingCards { get; init; }
    public int? SubmittedNotVerified { get; init; }
    public int? SubmittedEmployerVerified { get; init; }
    /// <summary>13 Dec 2026: Exemplar DRAFT and REJECTED card counts (null when Exemplar gave no named counts).</summary>
    public int? DraftCards { get; init; }
    public int? RejectedCards { get; init; }
    public int? MissingWeeks { get; init; }
    public string? LastCardFormatted { get; init; }
}

public sealed class ExemplarUnitProgress
{
    public bool IsConfigured { get; init; }
    public bool IsSuccessful { get; init; }
    public string? UserId { get; init; }
    public string? QualificationId { get; init; }
    /// <summary>4.0.0: the "status" of the qualification document already read for the figures (ACTIVE, INACTIVE, COMPLETED or WITHDRAWN). No extra call.</summary>
    public string QualificationStatus { get; init; } = "";
    public string DetailText { get; init; } = "";
    public Dictionary<string, UnitProfilingScores> Units { get; init; } = new(StringComparer.OrdinalIgnoreCase);
    public double? AveragePercent { get; init; }

    public ProfilingSnapshot ToSnapshot() => new()
    {
        Loaded = IsSuccessful,
        AveragePercent = AveragePercent,
        Units = Units
    };
}

/// <summary>4.0.0 Profiling attention (Frank, 6 Dec 2026 11:56am): paces the scan's Exemplar requests. Called before each request and with each
/// response, so the scan can keep to Exemplar's limit (about 100 requests a minute) and slow down on "too many requests". Read-only GETs only.</summary>
public interface IExemplarRequestGate
{
    Task WaitAsync(CancellationToken cancellationToken);
    /// <summary>The response status and headers (X-RateLimit-*, Retry-After). Never the body, never the token.</summary>
    void Observe(HttpStatusCode status, HttpResponseHeaders headers);
    /// <summary>How long to wait before retrying after HTTP 429 (Retry-After when sent, else a short back-off).</summary>
    TimeSpan BackOff(HttpResponseHeaders headers, int attempt);
}

/// <summary>4.0.0 Profiling attention scan options. Every figure is still read by the same parsing code as the single-student view.</summary>
public sealed class ExemplarScanOptions
{
    /// <summary>The Exemplar user ID saved by an earlier scan. The user search is skipped; a stale ID falls back to the search.</summary>
    public string? KnownUserId { get; init; }
    /// <summary>Skips the qualifications catalogue and the student's qualification list. Their answers were never used (see GetUnitProgressAsync).</summary>
    public bool SkipUnusedCalls { get; init; } = true;
    /// <summary>Skips a unit's progression/cards call only when the qualification document already gave both figures. The full path never lets
    /// the cards call change a figure the document gave (it only fills empty ones), so the result is identical (ExemplarScanAccuracyTests).</summary>
    public bool SkipCardsWhenQualificationHasBoth { get; init; } = true;
}

/// <summary>One student's scan answer: the lookup (missing weeks) and the unit figures, plus the number of HTTP requests made.</summary>
public sealed record ExemplarScanResult(ExemplarProfileLookup Lookup, ExemplarUnitProgress Progress, int Requests, bool RateLimited);

/// <summary>HTTP client for the Exemplar Profiling API. No compiled secrets.</summary>
public sealed class ExemplarProfilingClient
{
    public const string DefaultBaseUrl = "https://api.profiling.exemplarsystems.com.au";
    public const string FallbackQualificationId1 = "acab955d-09f4-4d04-ae6e-a6dc463a1e48";
    public const string FallbackQualificationId2 = "f7e89709-7528-446b-a71f-3cecbbd911b2";
    public const string NotConfiguredReason =
        "Set the Exemplar API token in Owner Settings or EXEMPLAR_API_TOKEN, or place ExemplarLogin.jar next to the app with Java 11 and EXEMPLAR_API_USERNAME / EXEMPLAR_API_PASSWORD.";
    public const string NotConfiguredInstallation = "Profiling API is not configured for this installation.";
    public const string QualificationIdNotConfigured = "Qualification ID is not configured.";

    private readonly HttpClient _http;
    private readonly string _baseUrl;
    private readonly string _settingsToken;
    private readonly string _qualificationId;
    private readonly bool _allowJar;
    private readonly string? _savedUsername;
    private readonly string? _savedPassword;
    private string? _cachedToken;
    private bool _jarAttempted;
    private string? _lastJarError;
    private HttpStatusCode? _lastHttpStatus;
    private string? _lastHttpPath;
    private static readonly HttpClient SharedHttp = CreateSharedHttp();
    private readonly bool _ownsHttp;
    // Sweep 15 Nov 2026: the token goes on each request. It used to be set on DefaultRequestHeaders of the one shared HttpClient, so two
    // clients (two lookups at once, or a lookup while signing in again) changed each other's header while requests were in flight.
    private string? _bearer;
    private readonly Dictionary<string, (DateTimeOffset Expires, ExemplarProfileLookup Lookup)> _lookupCache = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, (DateTimeOffset Expires, HttpStatusCode Status, JsonElement? Body)> _jsonCache = new(StringComparer.OrdinalIgnoreCase);
    private IExemplarRequestGate? _gate;
    private int _requests;
    private int _rateLimited;

    /// <summary>4.0.0 Profiling attention: the scan's own client paces through this gate, retries HTTP 429 after the back-off and HTTP 500 once,
    /// and signs in at most once (no retry loops). The single-student client never has a gate, so it works exactly as before.</summary>
    public IExemplarRequestGate? Gate { get => _gate; set => _gate = value; }

    /// <summary>HTTP requests sent by this client (cache hits are not counted). For the scan's measured calls per student.</summary>
    public int RequestCount => Volatile.Read(ref _requests);

    private static HttpClient CreateSharedHttp()
    {
        var http = new HttpClient();
        http.Timeout = TimeSpan.FromSeconds(30);
        return http;
    }

    public ExemplarProfilingClient(AppSettings settings, HttpMessageHandler? handler = null)
        : this(
            ResolveBaseUrl(settings.ExemplarApiBaseUrl),
            settings.ExemplarApiToken,
            settings.ExemplarQualificationId,
            handler,
            allowJar: true,
            savedUsername: settings.ExemplarApiUsername,
            savedPassword: settings.ExemplarApiPassword)
    {
    }

    public ExemplarProfilingClient(string? baseUrl, string? token, string? qualificationId, HttpMessageHandler? handler = null)
        : this(ResolveBaseUrl(baseUrl), token, qualificationId, handler, allowJar: false, savedUsername: null, savedPassword: null)
    {
    }

    private ExemplarProfilingClient(string baseUrl, string? token, string? qualificationId, HttpMessageHandler? handler, bool allowJar, string? savedUsername, string? savedPassword)
    {
        _baseUrl = baseUrl;
        _settingsToken = token?.Trim() ?? "";
        _qualificationId = qualificationId?.Trim() ?? "";
        _allowJar = allowJar;
        _savedUsername = savedUsername;
        _savedPassword = savedPassword;
        _ownsHttp = handler is not null;
        _http = handler is null ? SharedHttp : new HttpClient(handler, disposeHandler: false);
        if (_ownsHttp)
            _http.Timeout = TimeSpan.FromSeconds(30);
        var initial = CurrentToken();
        if (!string.IsNullOrWhiteSpace(initial))
            _bearer = initial;
    }

    public bool IsConfigured => !string.IsNullOrWhiteSpace(CurrentToken()) || (_allowJar && ExemplarLoginJar.CanAttemptLogin(_baseUrl, savedUsername: _savedUsername, savedPassword: _savedPassword));

    public string GetNotConfiguredReason()
    {
        if (!string.IsNullOrWhiteSpace(CurrentToken())) return "";
        if (!_allowJar) return NotConfiguredReason;
        if (!string.IsNullOrWhiteSpace(_lastJarError)) return _lastJarError;
        var readiness = ExemplarLoginJar.EvaluateReadiness(_baseUrl, savedUsername: _savedUsername, savedPassword: _savedPassword);
        return readiness.CanAttempt ? "" : readiness.Message;
    }

    public static string ConnectionStatus(AppSettings settings, JavaRuntime.SearchOptions? javaSearch = null)
    {
        var token = ExemplarLoginJar.StripBearerPrefix(settings.ExemplarApiToken)
                    ?? ExemplarLoginJar.StripBearerPrefix(Environment.GetEnvironmentVariable("EXEMPLAR_API_TOKEN"))
                    ?? ExemplarLoginJar.StripBearerPrefix(Environment.GetEnvironmentVariable("EXEMPLAR_BEARER_TOKEN"));
        var readiness = ExemplarLoginJar.EvaluateReadiness(
            string.IsNullOrWhiteSpace(settings.ExemplarApiBaseUrl) ? DefaultBaseUrl : settings.ExemplarApiBaseUrl,
            savedUsername: settings.ExemplarApiUsername,
            savedPassword: settings.ExemplarApiPassword,
            javaSearch: javaSearch);
        if (!string.IsNullOrWhiteSpace(token))
        {
            var java = readiness.JavaCompatible && readiness.Java is not null
                ? " (" + JavaRuntime.FormatChosen(readiness.Java) + ")"
                : "";
            return "Will sign in with a saved token" + java;
        }
        return readiness.Message;
    }

    public string TestConnection(JavaRuntime.SearchOptions? javaSearch = null)
    {
        if (!_allowJar && string.IsNullOrWhiteSpace(CurrentToken()))
            return NotConfiguredReason;
        var attempt = ExemplarLoginJar.TryRefreshTokenDetailed(_baseUrl, savedUsername: _savedUsername, savedPassword: _savedPassword, javaSearch: javaSearch);
        if (attempt.TokenReceived && !string.IsNullOrWhiteSpace(attempt.Token))
        {
            _cachedToken = attempt.Token;
            ExemplarTokenCache.Set(_baseUrl, attempt.Token);
            _lastJarError = null;
        }
        else
        {
            _lastJarError = attempt.Error;
        }
        return attempt.ToStatusText();
    }

    public static string ResolveBaseUrl(string? settingsOrCtorValue)
    {
        if (!string.IsNullOrWhiteSpace(settingsOrCtorValue) &&
            !string.Equals(settingsOrCtorValue.Trim(), DefaultBaseUrl, StringComparison.OrdinalIgnoreCase))
            return settingsOrCtorValue.Trim().TrimEnd('/');
        var env = Environment.GetEnvironmentVariable("EXEMPLAR_API_BASE_URL");
        if (!string.IsNullOrWhiteSpace(env))
            return env.Trim().TrimEnd('/');
        if (!string.IsNullOrWhiteSpace(settingsOrCtorValue))
            return settingsOrCtorValue.Trim().TrimEnd('/');
        return DefaultBaseUrl;
    }

    public IReadOnlyList<string> QualificationCandidates()
    {
        var list = new List<string>();
        void Add(string? value)
        {
            var id = value?.Trim();
            if (string.IsNullOrWhiteSpace(id)) return;
            if (list.Any(existing => string.Equals(existing, id, StringComparison.OrdinalIgnoreCase))) return;
            list.Add(id);
        }

        Add(_qualificationId);
        Add(Environment.GetEnvironmentVariable("EXEMPLAR_QUALIFICATION_ID"));
        Add(FallbackQualificationId1);
        Add(FallbackQualificationId2);
        return list;
    }

    /// <summary>1.0.0: the lookup, with its outcome kept for Tools, Health (no names or IDs, only whether Exemplar answered).</summary>
    public async Task<ExemplarProfileLookup> LookupStudentAsync(
        string firstName,
        string lastName,
        string? email,
        CancellationToken cancellationToken = default,
        string? studentId = null)
    {
        var r = await LookupStudentCoreAsync(firstName, lastName, email, cancellationToken, studentId).ConfigureAwait(false);
        if (r.IsConfigured)
        {
            var ok = r.IsSuccessful || r.StatusText == "Student not found";
            HealthLog.Record(HealthLog.Exemplar, ok, ok ? "Exemplar answered (" + r.StatusText + ")." : "Exemplar lookup failed: " + ExemplarLog.Sanitize(r.StatusText == "Error" && r.DetailText.StartsWith("Exemplar API", StringComparison.Ordinal) ? r.DetailText : r.StatusText));
        }
        return r;
    }

    private async Task<ExemplarProfileLookup> LookupStudentCoreAsync(
        string firstName,
        string lastName,
        string? email,
        CancellationToken cancellationToken,
        string? studentId)
    {
        var studentLabel = string.IsNullOrWhiteSpace(studentId) ? "(none)" : studentId.Trim();
        var cacheKey = (firstName + "|" + lastName + "|" + (email ?? "") + "|" + studentLabel).ToLowerInvariant();
        lock (_lookupCache)
        {
            if (_lookupCache.TryGetValue(cacheKey, out var hit) && hit.Expires > DateTimeOffset.UtcNow)
            {
                ExemplarLog.Write("lookup studentId=" + studentLabel + " cache=hit status=" + hit.Lookup.StatusText);
                return hit.Lookup;
            }
        }
        if (!EnsureAuthorized())
        {
            ExemplarLog.Write("lookup studentId=" + studentLabel + " skipped: not authorized");
            return new ExemplarProfileLookup
            {
                IsConfigured = false,
                StatusText = "Not configured",
                DetailText = GetNotConfiguredReason()
            };
        }

        try
        {
            var (user, httpStatus, kind, candidateCount) = await FindStudentAsync(firstName, lastName, email, cancellationToken).ConfigureAwait(false);
            var httpText = httpStatus.HasValue ? ((int)httpStatus.Value).ToString() : "n/a";
            ExemplarLog.Write("lookup studentId=" + studentLabel + " kind=" + kind + " http=" + httpText + " candidates=" + candidateCount + " match=" + (user is null ? "no" : "yes"));

            if (user is null && httpStatus is not null && httpStatus != HttpStatusCode.OK)
            {
                return new ExemplarProfileLookup
                {
                    IsConfigured = true,
                    StatusText = "Error",
                    DetailText = "Exemplar API request failed (HTTP " + (int)httpStatus + ")."
                };
            }

            if (user is null)
            {
                var notFound = new ExemplarProfileLookup
                {
                    IsConfigured = true,
                    StatusText = "Student not found",
                    DetailText = "No matching Exemplar student was found for the selected record."
                };
                CacheLookup(cacheKey, notFound, ExemplarSession.LookupTimeToLive);
                return notFound;
            }

            var matchedEmail = string.IsNullOrWhiteSpace(user.Email) ? email : user.Email;
            var success = await LookupFromUserIdAsync(user.Id, matchedEmail, firstName, lastName, studentLabel, cancellationToken).ConfigureAwait(false);
            CacheLookup(cacheKey, success, ExemplarSession.LookupTimeToLive);
            return success;
        }
        catch (Exception ex)
        {
            ExemplarLog.Write("lookup studentId=" + studentLabel + " error=" + ExemplarLog.Sanitize(ex.Message));
            return new ExemplarProfileLookup
            {
                IsConfigured = true,
                StatusText = "Error",
                DetailText = ex.Message
            };
        }
    }

    /// <summary>The lookup after the student is matched: the cards summary (missing weeks, card counts). Shared by the single-student
    /// lookup and the Profiling attention scan, so both read missing weeks with the same code.</summary>
    private async Task<ExemplarProfileLookup> LookupFromUserIdAsync(string? id, string? matchedEmail, string firstName, string lastName, string studentLabel, CancellationToken cancellationToken)
    {
        var cardsPath = "/api/v1/users/" + Uri.EscapeDataString(id ?? "") + "/cards/summary";
        var (cardsStatus, summary) = await GetJsonAsync(cardsPath, cancellationToken).ConfigureAwait(false);
        ExemplarLog.Write("lookup studentId=" + studentLabel + " cards http=" + (int)cardsStatus);

        int? missingWeeks = null;
        int? submittedNotVerified = null;
        int? submittedEmployerVerified = null;
        int? draftCards = null, rejectedCards = null;
        if (summary is JsonElement cards)
        {
            missingWeeks = ExemplarUserSearch.GetIntegerByPath(cards, "card_submission.missing_weeks")
                           ?? IntVal(cards, "missingWeeks", "missing_weeks");
            // 13 Dec 2026 fix: read by status name (SUBMITTED = not verified, APPROVED = employer verified). Exemplar's list has no fixed
            // order, so reading [0] and [1] swapped the two counts (2 submitted and 160 approved showed as 160 not verified and 2 verified).
            var counts = ExemplarUnitProgressParser.ReadCardStatusCounts(cards);
            submittedNotVerified = counts.Any ? counts.Submitted : IntVal(cards, "submittedNotVerified", "submitted_not_verified");
            submittedEmployerVerified = counts.Any ? counts.Approved : IntVal(cards, "submittedEmployerVerified", "submitted_employer_verified");
            draftCards = counts.Draft; rejectedCards = counts.Rejected;
        }

        var lastCard = summary is JsonElement s4 ? ExemplarUnitProgressParser.FormatLastCard(s4) : null;

        var success = new ExemplarProfileLookup
        {
            IsConfigured = true,
            IsSuccessful = true,
            StatusText = "Connected",
            DetailText = (firstName + " " + lastName).Trim(),
            UserId = id,
            MatchedEmail = matchedEmail,
            TotalCards = summary is JsonElement s1 ? IntVal(s1, "totalCards", "total_cards", "total") : null,
            CompletedCards = summary is JsonElement s2 ? IntVal(s2, "completedCards", "completed_cards", "completed") : null,
            PendingCards = summary is JsonElement s3 ? IntVal(s3, "pendingCards", "pending_cards", "pending") : null,
            SubmittedNotVerified = submittedNotVerified,
            SubmittedEmployerVerified = submittedEmployerVerified,
            DraftCards = draftCards,
            RejectedCards = rejectedCards,
            MissingWeeks = missingWeeks,
            LastCardFormatted = lastCard
        };
        return success;
    }

    public async Task<ExemplarUnitProgress> GetUnitProgressAsync(
        string firstName,
        string lastName,
        string? email,
        IEnumerable<string>? unitCodes = null,
        CancellationToken cancellationToken = default,
        string? studentId = null) =>
        (await UnitProgressCoreAsync(firstName, lastName, email, unitCodes, cancellationToken, studentId, scan: null).ConfigureAwait(false)).Progress;

    /// <summary>4.0.0 Profiling attention: one student for the scan. The same lookup and unit parsing as the single-student view
    /// (<see cref="GetUnitProgressAsync"/>), with the unused calls skipped and a saved Exemplar user ID reused.</summary>
    public async Task<ExemplarScanResult> ScanStudentAsync(
        string firstName,
        string lastName,
        string? email,
        IEnumerable<string> unitCodes,
        ExemplarScanOptions options,
        string? studentId = null,
        CancellationToken cancellationToken = default)
    {
        var before = RequestCount;
        var limitedBefore = Volatile.Read(ref _rateLimited);
        var (lookup, progress) = await UnitProgressCoreAsync(firstName, lastName, email, unitCodes, cancellationToken, studentId, options).ConfigureAwait(false);
        // A saved user ID that no longer loads a qualification falls back to the normal search once.
        if (!string.IsNullOrWhiteSpace(options.KnownUserId) && !progress.IsSuccessful && progress.IsConfigured)
        {
            var again = new ExemplarScanOptions { KnownUserId = null, SkipUnusedCalls = options.SkipUnusedCalls, SkipCardsWhenQualificationHasBoth = options.SkipCardsWhenQualificationHasBoth };
            (lookup, progress) = await UnitProgressCoreAsync(firstName, lastName, email, unitCodes, cancellationToken, studentId, again).ConfigureAwait(false);
        }
        return new ExemplarScanResult(lookup, progress, RequestCount - before, Volatile.Read(ref _rateLimited) > limitedBefore);
    }

    private async Task<(ExemplarProfileLookup Lookup, ExemplarUnitProgress Progress)> UnitProgressCoreAsync(
        string firstName,
        string lastName,
        string? email,
        IEnumerable<string>? unitCodes,
        CancellationToken cancellationToken,
        string? studentId,
        ExemplarScanOptions? scan)
    {
        if (!EnsureAuthorized())
        {
            var notConfigured = new ExemplarProfileLookup { IsConfigured = false, StatusText = "Not configured", DetailText = GetNotConfiguredReason() };
            return (notConfigured, new ExemplarUnitProgress
            {
                IsConfigured = false,
                DetailText = LeaGating.ApiUnavailableText
            });
        }

        ExemplarProfileLookup lookup;
        if (!string.IsNullOrWhiteSpace(scan?.KnownUserId))
        {
            var label = string.IsNullOrWhiteSpace(studentId) ? "(none)" : studentId.Trim();
            try { lookup = await LookupFromUserIdAsync(scan.KnownUserId, email, firstName, lastName, label, cancellationToken).ConfigureAwait(false); }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                lookup = new ExemplarProfileLookup { IsConfigured = true, StatusText = "Error", DetailText = ex.Message };
            }
        }
        else
            lookup = await LookupStudentAsync(firstName, lastName, email, cancellationToken, studentId).ConfigureAwait(false);
        if (!lookup.IsSuccessful || string.IsNullOrWhiteSpace(lookup.UserId))
        {
            return (lookup, new ExemplarUnitProgress
            {
                IsConfigured = true,
                DetailText = string.IsNullOrWhiteSpace(lookup.DetailText) ? lookup.StatusText : lookup.DetailText
            });
        }

        // Catalog and the student's qualification list are fetched like v3.2; failures are ignored and the list is not used to pick an id.
        // 4.0.0 Profiling attention: the scan skips these two (their answers are never read).
        if (scan is not { SkipUnusedCalls: true })
        {
            _ = await GetJsonAsync("/api/v1/qualifications", cancellationToken).ConfigureAwait(false);
            _ = await GetJsonAsync("/api/v1/users/" + Uri.EscapeDataString(lookup.UserId) + "/qualifications", cancellationToken).ConfigureAwait(false);
        }

        var candidates = QualificationCandidates();
        if (candidates.Count == 0)
        {
            return (lookup, new ExemplarUnitProgress
            {
                IsConfigured = true,
                DetailText = QualificationIdNotConfigured
            });
        }

        var studentLabel = string.IsNullOrWhiteSpace(studentId) ? "(none)" : studentId.Trim();
        string? chosen = null;
        JsonElement? qualificationDoc = null;
        foreach (var candidate in candidates)
        {
            var path = $"/api/v1/users/{Uri.EscapeDataString(lookup.UserId)}/qualifications/{Uri.EscapeDataString(candidate)}";
            var (qualStatus, qual) = await GetJsonAsync(path, cancellationToken).ConfigureAwait(false);
            ExemplarLog.Write("unit-progress studentId=" + studentLabel + " qual http=" + (int)qualStatus);
            if (qual is not null)
            {
                chosen = candidate;
                qualificationDoc = qual;
                ExemplarLog.Write("unit-progress studentId=" + studentLabel + " chosen qualification=" + candidate);
                break;
            }
        }

        if (chosen is null)
        {
            return (lookup, new ExemplarUnitProgress
            {
                IsConfigured = true,
                UserId = lookup.UserId,
                DetailText = "No configured qualification could be loaded for this student."
            });
        }

        var codes = (unitCodes ?? CompletionRules.CorrectOrder)
            .Where(c => !string.IsNullOrWhiteSpace(c))
            .Select(c => c.Trim().ToUpperInvariant())
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
        var requested = new HashSet<string>(codes, StringComparer.OrdinalIgnoreCase);
        var drafts = new Dictionary<string, UnitPercentDraft>(StringComparer.OrdinalIgnoreCase);
        foreach (var code in codes)
            drafts[code] = new UnitPercentDraft { UnitCode = code };

        if (qualificationDoc is JsonElement qualRoot)
            ExemplarUnitProgressParser.CollectExperienceAndDemonstration(qualRoot, drafts, requested);

        var units = new Dictionary<string, UnitProfilingScores>(StringComparer.OrdinalIgnoreCase);
        var percents = new List<double>();
        foreach (var code in codes)
        {
            var draft = drafts[code];
            JsonElement? doc = null;
            // 4.0.0 Profiling attention: the cards call can only fill an empty figure, so the scan skips it when the document gave both.
            if (scan is { SkipCardsWhenQualificationHasBoth: true } && draft.Experience is not null && draft.Demonstration is not null)
            {
                ExemplarLog.Write("unit-progress studentId=" + studentLabel + " unit=" + code + " cards skipped (both figures in the qualification document)");
            }
            else
            {
                var cardsPath = $"/api/v1/users/{Uri.EscapeDataString(lookup.UserId)}/qualifications/{Uri.EscapeDataString(chosen)}/units/{Uri.EscapeDataString(code)}/progression/cards";
                (var cardsStatus, doc) = await GetJsonAsync(cardsPath, cancellationToken).ConfigureAwait(false);
                ExemplarLog.Write("unit-progress studentId=" + studentLabel + " unit=" + code + " http=" + (int)cardsStatus);
            }

            double? exp = draft.Experience;
            double? demo = draft.Demonstration;
            if (doc is JsonElement cards)
            {
                draft.ExperienceCardsRawJson = ExemplarUnitProgressParser.TryGetFirstCardListRawJson(cards, "experience_cards", "experienceCards");
                draft.DemonstrationCardsRawJson = ExemplarUnitProgressParser.TryGetFirstCardListRawJson(cards, "demonstration_cards", "demonstrationCards");
                var experienceObj = Object(cards, "experience");
                var demonstrationObj = Object(cards, "demonstration");
                if (exp is null && (Percent(cards, "experienceCardsPercentage", "experience_cards_percentage", "experiencePercentage") ?? Percent(experienceObj, "percentage", "percent")) is { } e1) { exp = e1; draft.ExperienceSource = "cards endpoint"; }
                if (demo is null && (Percent(cards, "demonstrationCardsPercentage", "demonstration_cards_percentage", "demonstrationPercentage") ?? Percent(demonstrationObj, "percentage", "percent")) is { } d1) { demo = d1; draft.DemonstrationSource = "cards endpoint"; }
                if (exp is null && ExemplarUnitProgressParser.TryComputeCardsPercent(draft.ExperienceCardsRawJson) is { } e2) { exp = e2; draft.ExperienceSource = "cards count"; }
                if (demo is null && ExemplarUnitProgressParser.TryComputeCardsPercent(draft.DemonstrationCardsRawJson) is { } d2) { demo = d2; draft.DemonstrationSource = "cards count"; }
            }

            // 4.0.0: 3.0.0 item 6 (one figure only -> the other is 0%) applies only after every source, cards included.
            draft.Experience = exp; draft.Demonstration = demo;
            ExemplarUnitProgressParser.FillMissingWithZero(new Dictionary<string, UnitPercentDraft> { [code] = draft });
            if (exp is null && draft.Experience is not null) draft.ExperienceSource = "zero (only Demonstration sent)";
            if (demo is null && draft.Demonstration is not null) draft.DemonstrationSource = "zero (only Experience sent)";
            exp = draft.Experience; demo = draft.Demonstration;
            // EHA-54: one line per unit with the figures and where they came from (no names, emails or tokens).
            ExemplarLog.Write("unit-progress studentId=" + studentLabel + " qualification=" + chosen + " unit=" + code
                + " experience=" + ExemplarUnitProgressParser.FormatPercent(exp) + " (" + (draft.ExperienceSource ?? "none") + ")"
                + " demonstration=" + ExemplarUnitProgressParser.FormatPercent(demo) + " (" + (draft.DemonstrationSource ?? "none") + ")");
            units[code] = new UnitProfilingScores(exp, demo);
            if (exp.HasValue) percents.Add(exp.Value);
            if (demo.HasValue) percents.Add(demo.Value);
        }

        return (lookup, new ExemplarUnitProgress
        {
            IsConfigured = true,
            IsSuccessful = true,
            UserId = lookup.UserId,
            QualificationId = chosen,
            QualificationStatus = qualificationDoc is JsonElement statusDoc ? ExemplarStatus.FromQualificationDocument(statusDoc) : "",
            DetailText = lookup.DetailText,
            Units = units,
            AveragePercent = LeaGating.ComputeAveragePercent(units)
        });
    }

    public static string FormatStatusLine(ExemplarProfileLookup lookup)
    {
        if (!lookup.IsConfigured)
            return string.IsNullOrWhiteSpace(lookup.DetailText) ? "Not configured" : lookup.DetailText;
        if (!lookup.IsSuccessful) return lookup.StatusText + (string.IsNullOrWhiteSpace(lookup.DetailText) ? "" : " | " + lookup.DetailText);
        return string.IsNullOrWhiteSpace(lookup.StatusText) ? "Connected" : lookup.StatusText;
    }

    /// <summary>
    /// Teacher Home Profiling API label, matching V3.2 wording: "Connected" on success,
    /// or a short issue such as "Student not found", "Error", "Not configured" or "Not connected".
    /// Java paths, versions and login details stay in exemplar.log (see DetailText).
    /// </summary>
    public static string LabelStatus(ExemplarProfileLookup lookup)
    {
        if (lookup.IsSuccessful) return "Connected";
        if (!lookup.IsConfigured)
            return string.IsNullOrWhiteSpace(lookup.StatusText) ? "Not connected" : lookup.StatusText;
        return string.IsNullOrWhiteSpace(lookup.StatusText) ? "Not connected" : lookup.StatusText;
    }

    public bool WarmupAuthorization() => EnsureAuthorized();

    /// <summary>4.0.0 #20: the Lighthouse resit automation uses the Hub's existing Exemplar login. The token is never logged.</summary>
    public string? BearerForApi() => EnsureAuthorized() ? _bearer : null;
    public string ApiBaseUrl => _baseUrl;
    /// <summary>4.0.0 #20: a 401 from a Lighthouse call drops the cached token so the next call signs in again.</summary>
    public void TokenRejected() => ClearCachedToken();
    /// <summary>4.0.0 #20: the Exemplar user ID (moodleId) for a student, by email then name. Null when not found.</summary>
    public async Task<string?> UserIdAsync(string firstName, string lastName, string? email, CancellationToken cancellationToken = default)
    {
        if (!EnsureAuthorized()) return null;
        var (user, _, _, _) = await FindStudentAsync(firstName, lastName, email, cancellationToken).ConfigureAwait(false);
        return string.IsNullOrWhiteSpace(user?.Id) ? null : user!.Id;
    }

    public void DisposeSharedResources()
    {
        _lookupCache.Clear();
        _jsonCache.Clear();
        if (_ownsHttp)
            _http.Dispose();
    }

    private string? CurrentToken()
    {
        if (!string.IsNullOrWhiteSpace(_cachedToken)) return _cachedToken;
        var token = ExemplarLoginJar.StripBearerPrefix(_settingsToken);
        if (string.IsNullOrWhiteSpace(token))
            token = ExemplarLoginJar.StripBearerPrefix(Environment.GetEnvironmentVariable("EXEMPLAR_API_TOKEN"));
        if (string.IsNullOrWhiteSpace(token))
            token = ExemplarLoginJar.StripBearerPrefix(Environment.GetEnvironmentVariable("EXEMPLAR_BEARER_TOKEN"));
        if (!string.IsNullOrWhiteSpace(token))
        {
            _cachedToken = token;
            ExemplarTokenCache.Set(_baseUrl, token);
            return _cachedToken;
        }
        var cached = ExemplarTokenCache.TryGet(_baseUrl);
        if (!string.IsNullOrWhiteSpace(cached))
            _cachedToken = cached;
        return _cachedToken;
    }

    private bool EnsureAuthorized()
    {
        var token = CurrentToken();
        if (string.IsNullOrWhiteSpace(token) && _allowJar)
            token = TryJarToken();
        if (string.IsNullOrWhiteSpace(token)) return false;
        _bearer = token;
        return true;
    }

    private string? TryJarToken()
    {
        var existing = ExemplarTokenCache.TryGet(_baseUrl);
        if (!string.IsNullOrWhiteSpace(existing))
        {
            _cachedToken = existing;
            return _cachedToken;
        }
        if (_jarAttempted) return _cachedToken;
        _jarAttempted = true;
        ExemplarLog.Write("signing in with Exemplar login JAR (once per token lifetime)");
        var attempt = ExemplarLoginJar.TryRefreshTokenDetailed(_baseUrl, savedUsername: _savedUsername, savedPassword: _savedPassword);
        _lastJarError = attempt.Error;
        if (attempt.TokenReceived && !string.IsNullOrWhiteSpace(attempt.Token))
        {
            _cachedToken = attempt.Token;
            ExemplarTokenCache.Set(_baseUrl, attempt.Token);
            ExemplarLog.Write("Exemplar token cached until " + (ExemplarTokenCache.ExpiryFromJwt(attempt.Token)?.ToString("u") ?? "default expiry"));
        }
        else if (!string.IsNullOrWhiteSpace(attempt.Error))
        {
            ExemplarLog.Write("sign-in error=" + ExemplarLog.Sanitize(attempt.Error));
        }
        return _cachedToken;
    }

    private void ClearCachedToken()
    {
        _cachedToken = null;
        if (_gate is null) _jarAttempted = false;   // 4.0.0 Profiling attention: the scan signs in once at most
        _lastJarError = null;
        _lookupCache.Clear();
        ExemplarTokenCache.Clear();
        _bearer = null;
    }

    private async Task<(ExemplarUserCandidate? User, HttpStatusCode? Status, string Kind, int Candidates)> FindStudentAsync(string firstName, string lastName, string? email, CancellationToken cancellationToken)
    {
        var path = ExemplarUserSearch.BuildSearchPath(firstName, lastName, email);
        var kind = ExemplarUserSearch.LookupKind(email);
        var (status, doc) = await GetJsonAsync(path, cancellationToken).ConfigureAwait(false);
        if (doc is null) return (null, status, kind, 0);
        var candidates = ExemplarUserSearch.Collect(doc.Value);
        var best = ExemplarUserSearch.SelectBest(candidates, firstName, lastName, email);
        return (best, status, kind, candidates.Count);
    }

    private async Task<(HttpStatusCode Status, JsonElement? Body)> GetJsonAsync(string path, CancellationToken cancellationToken)
    {
        async Task<(HttpStatusCode Status, string Body)> Send()
        {
            var attempt = 0;
            var retried500 = false;
            while (true)
            {
                if (_gate is not null) await _gate.WaitAsync(cancellationToken).ConfigureAwait(false);
                using var request = new HttpRequestMessage(HttpMethod.Get, _baseUrl + path);
                request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
                if (_bearer is { } b) request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", b);
                Interlocked.Increment(ref _requests);
                using var response = await _http.SendAsync(request, cancellationToken).ConfigureAwait(false);
                var json = await response.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);
                if (_gate is null) return (response.StatusCode, json);
                _gate.Observe(response.StatusCode, response.Headers);
                // 4.0.0 Profiling attention: "too many requests" waits for Retry-After (or a short back-off) and tries again, up to 4 times.
                if (response.StatusCode == (HttpStatusCode)429 && attempt < 4)
                {
                    Interlocked.Increment(ref _rateLimited);
                    var wait = _gate.BackOff(response.Headers, ++attempt);
                    ExemplarLog.Write("scan: Exemplar said too many requests; waiting " + (int)wait.TotalSeconds + "s");
                    await Task.Delay(wait, cancellationToken).ConfigureAwait(false);
                    continue;
                }
                // A server error is retried once, then the student is marked Couldn't check.
                if (response.StatusCode == HttpStatusCode.InternalServerError && !retried500)
                {
                    retried500 = true;
                    continue;
                }
                return (response.StatusCode, json);
            }
        }

        var ttl = JsonCacheLifetime(path);
        if (ttl is not null)
        {
            lock (_jsonCache)
            {
                if (_jsonCache.TryGetValue(path, out var hit) && hit.Expires > DateTimeOffset.UtcNow)
                    return (hit.Status, hit.Body);
            }
        }

        var (status, body) = await Send().ConfigureAwait(false);
        if (status == HttpStatusCode.Unauthorized && _allowJar)
        {
            ClearCachedToken();
            if (EnsureAuthorized())
                (status, body) = await Send().ConfigureAwait(false);
        }

        _lastHttpStatus = status;
        _lastHttpPath = path;
        if (status != HttpStatusCode.OK) return (status, null);
        if (string.IsNullOrWhiteSpace(body)) return (status, null);
        var parsed = JsonDocument.Parse(body).RootElement.Clone();
        if (ttl is not null)
        {
            lock (_jsonCache)
                _jsonCache[path] = (DateTimeOffset.UtcNow.Add(ttl.Value), status, parsed);
        }
        return (status, parsed);
    }

    private static TimeSpan? JsonCacheLifetime(string path)
    {
        if (path.Contains("/qualifications", StringComparison.OrdinalIgnoreCase))
            return ExemplarSession.QualificationTimeToLive;
        if (path.Contains("/progression", StringComparison.OrdinalIgnoreCase))
            return ExemplarSession.LookupTimeToLive;
        return null;
    }

    private void CacheLookup(string key, ExemplarProfileLookup lookup, TimeSpan ttl)
    {
        lock (_lookupCache)
            _lookupCache[key] = (DateTimeOffset.UtcNow.Add(ttl), lookup);
    }

    private static string? Text(JsonElement element, params string[] names)
    {
        if (element.ValueKind != JsonValueKind.Object) return null;
        foreach (var name in names)
        {
            if (element.TryGetProperty(name, out var value) && value.ValueKind is JsonValueKind.String or JsonValueKind.Number)
                return value.ToString();
        }
        return null;
    }

    private static int? IntVal(JsonElement? element, params string[] names)
    {
        if (element is not { ValueKind: JsonValueKind.Object } obj) return null;
        foreach (var name in names)
        {
            if (obj.TryGetProperty(name, out var value) && value.TryGetInt32(out var n)) return n;
            if (obj.TryGetProperty(name, out value) && value.ValueKind == JsonValueKind.Number && value.TryGetDouble(out var d))
                return (int)Math.Round(d);
        }
        return null;
    }

    private static double? Percent(JsonElement? element, params string[] names)
    {
        if (element is not { ValueKind: JsonValueKind.Object } obj) return null;
        foreach (var name in names)
        {
            if (obj.TryGetProperty(name, out var value) && value.TryGetDouble(out var d)) return d;
        }
        return null;
    }

    private static JsonElement? Object(JsonElement element, string name)
    {
        if (element.ValueKind == JsonValueKind.Object && element.TryGetProperty(name, out var value) && value.ValueKind == JsonValueKind.Object)
            return value;
        return null;
    }
}
