using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>DPAPI-protected Exemplar session token (not the settings secret file). Linux tests use memory only.</summary>
internal sealed class DpapiTokenCache : IProtectedTokenCache
{
    private readonly string _filePath;

    public DpapiTokenCache(string? filePath = null)
    {
        _filePath = filePath ?? Path.Combine(AppPaths.Root, "exemplar.session");
    }

    public void Save(string key, string token, DateTimeOffset expiresUtc)
    {
        if (!OperatingSystem.IsWindows()) return;
        var payload = JsonSerializer.Serialize(new DiskEntry { Key = key, Token = token, Expires = expiresUtc });
        var bytes = Encoding.UTF8.GetBytes(payload);
        var protectedBytes = ProtectedData.Protect(bytes, optionalEntropy: null, DataProtectionScope.CurrentUser);
        var directory = Path.GetDirectoryName(_filePath);
        if (!string.IsNullOrEmpty(directory))
            Directory.CreateDirectory(directory);
        File.WriteAllBytes(_filePath, protectedBytes);
    }

    public bool TryLoad(string key, out string token, out DateTimeOffset expiresUtc)
    {
        token = "";
        expiresUtc = default;
        if (!OperatingSystem.IsWindows() || !File.Exists(_filePath)) return false;
        try
        {
            var protectedBytes = File.ReadAllBytes(_filePath);
            var bytes = ProtectedData.Unprotect(protectedBytes, optionalEntropy: null, DataProtectionScope.CurrentUser);
            var entry = JsonSerializer.Deserialize<DiskEntry>(Encoding.UTF8.GetString(bytes));
            if (entry is null || !string.Equals(entry.Key, key, StringComparison.Ordinal) || string.IsNullOrWhiteSpace(entry.Token))
                return false;
            token = entry.Token;
            expiresUtc = entry.Expires;
            return true;
        }
        catch
        {
            return false;
        }
    }

    public void Clear(string key)
    {
        try
        {
            if (File.Exists(_filePath))
                File.Delete(_filePath);
        }
        catch { /* ignore */ }
    }

    private sealed class DiskEntry
    {
        public string Key { get; set; } = "";
        public string Token { get; set; } = "";
        public DateTimeOffset Expires { get; set; }
    }
}
