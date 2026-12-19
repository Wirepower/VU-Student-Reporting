namespace VUSR.SharePoint.Core;

/// <summary>
/// Reuses one Exemplar client (and HttpClient / token) for the process so Teacher Home
/// does not run the login JAR or rebuild HTTP state on every student change.
/// </summary>
public static class ExemplarSession
{
    public static TimeSpan LookupTimeToLive { get; set; } = TimeSpan.FromMinutes(2);
    public static TimeSpan QualificationTimeToLive { get; set; } = TimeSpan.FromMinutes(15);

    private static readonly object Gate = new();
    private static ExemplarProfilingClient? _client;
    private static string _key = "";

    /// <summary>4.0.0 review 6 Dec: the key also changes when the saved password or token changes (a one-way fingerprint, never the value), so
    /// a new password saved in Settings is used at once. Before, the old client kept the old password, and after one failed sign-in it never
    /// tried again until the Hub was restarted.</summary>
    public static string CacheKey(AppSettings settings) =>
        (settings.ExemplarApiBaseUrl ?? "") + "|" +
        (settings.ExemplarQualificationId ?? "") + "|" +
        (settings.ExemplarApiUsername ?? "") + "|" +
        Fingerprint(settings.ExemplarApiPassword) + "|" +
        (string.IsNullOrWhiteSpace(settings.ExemplarApiToken) ? "" : "token:" + Fingerprint(settings.ExemplarApiToken));

    /// <summary>A short one-way fingerprint of a secret (empty for none). The secret itself is never kept in the key or logged.</summary>
    internal static string Fingerprint(string? secret)
    {
        if (string.IsNullOrEmpty(secret)) return "";
        var hash = System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.UTF8.GetBytes("vutt-exemplar-key|" + secret));
        return Convert.ToHexString(hash, 0, 8);
    }

    public static ExemplarProfilingClient Get(AppSettings settings, HttpMessageHandler? handler = null)
    {
        if (handler is not null)
            return new ExemplarProfilingClient(settings, handler);
        var key = CacheKey(settings);
        lock (Gate)
        {
            if (_client is not null && _key == key)
                return _client;
            _client?.DisposeSharedResources();
            _client = new ExemplarProfilingClient(settings);
            _key = key;
            return _client;
        }
    }

    public static void Reset()
    {
        lock (Gate)
        {
            _client?.DisposeSharedResources();
            _client = null;
            _key = "";
        }
        ExemplarTokenCache.Clear();
    }

    /// <summary>Sign in once in the background so the first student lookup can reuse the token.</summary>
    public static Task WarmupAsync(AppSettings settings, CancellationToken cancellationToken = default) =>
        Task.Run(() =>
        {
            try
            {
                var client = Get(settings);
                client.WarmupAuthorization();
            }
            catch (Exception ex)
            {
                ExemplarLog.Write("warmup error=" + ExemplarLog.Sanitize(ex.Message));
            }
        }, cancellationToken);
}
