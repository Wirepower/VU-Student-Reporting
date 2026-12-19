using System.Text;

namespace VUSR.SharePoint.Core;

/// <summary>
/// Lightly obfuscated embedded Exemplar login constants (generated at build time).
/// Never log or display these values outside the password-gated Settings screen.
/// </summary>
internal static partial class ExemplarEmbeddedCredentials
{
    private static readonly byte[] Key = { 0x5A, 0x3C, 0x91, 0xE7, 0x22, 0xB4, 0x6D, 0x0F };

    public static bool HasCredentials =>
        UserBytes.Length > 0 && PassBytes.Length > 0;

    public static string? Username => Decode(UserBytes);
    public static string? Password => Decode(PassBytes);

    private static string? Decode(byte[] data)
    {
        if (data is null || data.Length == 0) return null;
        var plain = new byte[data.Length];
        for (var i = 0; i < data.Length; i++)
            plain[i] = (byte)(data[i] ^ Key[i % Key.Length]);
        var text = Encoding.UTF8.GetString(plain).Trim();
        return string.IsNullOrEmpty(text) ? null : text;
    }
}
