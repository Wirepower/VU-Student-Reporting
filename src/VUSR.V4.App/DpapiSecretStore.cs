using System.Security.Cryptography;
using System.Text;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>Stores Exemplar API credentials encrypted with Windows DPAPI (current user).</summary>
internal sealed class DpapiSecretStore : ISecretStore
{
    private readonly string _filePath;

    public DpapiSecretStore(string? filePath = null)
    {
        _filePath = filePath ?? AppPaths.ExemplarTokenFile;
    }

    public ExemplarSecrets LoadExemplarSecrets()
    {
        try
        {
            if (!File.Exists(_filePath)) return new ExemplarSecrets();
            var protectedBytes = File.ReadAllBytes(_filePath);
            if (protectedBytes.Length == 0) return new ExemplarSecrets();
            string text;
            try
            {
                var bytes = ProtectedData.Unprotect(protectedBytes, optionalEntropy: null, DataProtectionScope.CurrentUser);
                text = Encoding.UTF8.GetString(bytes);
            }
            catch (CryptographicException)
            {
                // Legacy or non-Windows file written as plain text.
                text = Encoding.UTF8.GetString(protectedBytes);
            }
            return ExemplarSecretFile.ReadFromText(text);
        }
        catch (IOException)
        {
            return new ExemplarSecrets();
        }
    }

    public void SaveExemplarSecrets(ExemplarSecrets secrets)
    {
        var directory = Path.GetDirectoryName(_filePath);
        if (!string.IsNullOrEmpty(directory))
            Directory.CreateDirectory(directory);

        var empty = string.IsNullOrWhiteSpace(secrets.Token) &&
                    string.IsNullOrWhiteSpace(secrets.Username) &&
                    string.IsNullOrWhiteSpace(secrets.Password) &&
                    string.IsNullOrWhiteSpace(secrets.SettingsPassword) &&
                    string.IsNullOrWhiteSpace(secrets.OwnerPassword);
        if (empty)
        {
            if (File.Exists(_filePath)) File.Delete(_filePath);
            return;
        }

        var json = System.Text.Json.JsonSerializer.Serialize(secrets);
        var bytes = Encoding.UTF8.GetBytes(json);
        var protectedBytes = ProtectedData.Protect(bytes, optionalEntropy: null, DataProtectionScope.CurrentUser);
        File.WriteAllBytes(_filePath, protectedBytes);
    }
}
