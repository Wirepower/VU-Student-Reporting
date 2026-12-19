using System.Text;

namespace VUSR.SharePoint.Core;

/// <summary>
/// Lightly obfuscated built-in Settings and Owner/Admin passwords (generated at build time
/// from V3.2's adminPasswords literals). Never log or print these values. The Settings
/// screen may show them behind the UL gate.
/// </summary>
internal static partial class AdminEmbeddedPasswords
{
    private static readonly byte[] Key = { 0xA3, 0x17, 0xC8, 0x5E, 0x90, 0x2B, 0xF4, 0x61 };

    public static bool HasSettingsDefault => !string.IsNullOrEmpty(SettingsDefault);

    public static bool HasOwnerDefault => !string.IsNullOrEmpty(OwnerDefault);

    public static string? SettingsDefault => Decode(SettingsBytes);

    public static string? OwnerDefault => Decode(OwnerBytes);

    private static string? Decode(byte[] data)
    {
        if (data is null || data.Length == 0) return null;
        var plain = new byte[data.Length];
        for (var i = 0; i < data.Length; i++)
            plain[i] = (byte)(data[i] ^ Key[i % Key.Length]);
        var text = Encoding.UTF8.GetString(plain);
        return string.IsNullOrEmpty(text) ? null : text;
    }
}
