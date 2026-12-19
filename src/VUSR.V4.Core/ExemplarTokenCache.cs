using System.Text;
using System.Text.Json;

namespace VUSR.SharePoint.Core;

/// <summary>Optional on-disk store for a reused Exemplar API token (DPAPI on Windows).</summary>
public interface IProtectedTokenCache
{
    void Save(string key, string token, DateTimeOffset expiresUtc);
    bool TryLoad(string key, out string token, out DateTimeOffset expiresUtc);
    void Clear(string key);
}

/// <summary>Process-wide Exemplar token, with optional encrypted disk backing and JWT expiry.</summary>
public static class ExemplarTokenCache
{
    public static TimeSpan DefaultLifetime { get; set; } = TimeSpan.FromHours(8);
    public static TimeSpan RefreshSkew { get; set; } = TimeSpan.FromMinutes(1);

    private static readonly object Gate = new();
    private static string? _key;
    private static string? _token;
    private static DateTimeOffset _expires;
    private static IProtectedTokenCache? _disk;

    public static void UseDisk(IProtectedTokenCache? disk)
    {
        lock (Gate) _disk = disk;
    }

    public static void Clear()
    {
        IProtectedTokenCache? disk;
        string? key;
        lock (Gate)
        {
            key = _key;
            disk = _disk;
            _key = null;
            _token = null;
            _expires = default;
        }
        if (disk is not null && !string.IsNullOrWhiteSpace(key))
        {
            try { disk.Clear(key); } catch { /* ignore */ }
        }
    }

    public static string? TryGet(string key)
    {
        var now = DateTimeOffset.UtcNow + RefreshSkew;
        lock (Gate)
        {
            if (string.Equals(_key, key, StringComparison.Ordinal) &&
                !string.IsNullOrWhiteSpace(_token) &&
                _expires > now)
                return _token;
        }

        IProtectedTokenCache? disk;
        lock (Gate) disk = _disk;
        if (disk is not null && disk.TryLoad(key, out var token, out var expires) && expires > now && !string.IsNullOrWhiteSpace(token))
        {
            lock (Gate)
            {
                _key = key;
                _token = token;
                _expires = expires;
            }
            return token;
        }
        return null;
    }

    public static void Set(string key, string token)
    {
        if (string.IsNullOrWhiteSpace(key) || string.IsNullOrWhiteSpace(token)) return;
        var expires = ExpiryFromJwt(token) ?? DateTimeOffset.UtcNow.Add(DefaultLifetime);
        lock (Gate)
        {
            _key = key;
            _token = token;
            _expires = expires;
        }
        IProtectedTokenCache? disk;
        lock (Gate) disk = _disk;
        if (disk is not null)
        {
            try { disk.Save(key, token, expires); } catch { /* disk cache is best-effort */ }
        }
    }

    public static DateTimeOffset? ExpiryFromJwt(string token)
    {
        try
        {
            var parts = token.Split('.');
            if (parts.Length < 2) return null;
            var payload = parts[1].Replace('-', '+').Replace('_', '/');
            switch (payload.Length % 4)
            {
                case 2: payload += "=="; break;
                case 3: payload += "="; break;
            }
            using var doc = JsonDocument.Parse(Encoding.UTF8.GetString(Convert.FromBase64String(payload)));
            if (doc.RootElement.TryGetProperty("exp", out var exp) && exp.TryGetInt64(out var seconds))
                return DateTimeOffset.FromUnixTimeSeconds(seconds);
        }
        catch
        {
            // Not a JWT, or unreadable — fall back to the default lifetime.
        }
        return null;
    }
}
