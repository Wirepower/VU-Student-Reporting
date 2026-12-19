using System.Text;
using System.Text.RegularExpressions;

namespace VUSR.SharePoint.Core;

public sealed record OutlookSignatureFile(string Name, string Path);

/// <summary>
/// Reads Outlook signatures from a folder (normally %APPDATA%\Microsoft\Signatures).
/// Images are inlined as base64 at import time so the stored HTML can be used on any PC.
/// This is a global signature, not per-user or per-PC, once it has been saved to SAR_Assets.
/// </summary>
public static class OutlookSignatures
{
    public static string DefaultFolder =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Microsoft", "Signatures");

    public static IReadOnlyList<OutlookSignatureFile> List(string? folder = null)
    {
        folder ??= DefaultFolder;
        if (string.IsNullOrWhiteSpace(folder) || !Directory.Exists(folder))
            return Array.Empty<OutlookSignatureFile>();

        var chosen = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        IEnumerable<string> Files(string pattern)
        {
            try { return Directory.EnumerateFiles(folder, pattern); }
            catch { return Array.Empty<string>(); }
        }

        foreach (var path in Files("*.htm").Concat(Files("*.html")).OrderBy(p => p, StringComparer.OrdinalIgnoreCase))
        {
            var name = Path.GetFileNameWithoutExtension(path);
            if (string.IsNullOrWhiteSpace(name)) continue;
            if (chosen.TryGetValue(name, out var existing) &&
                existing.EndsWith(".htm", StringComparison.OrdinalIgnoreCase))
                continue;
            chosen[name] = path;
        }

        return chosen
            .OrderBy(kv => kv.Key, StringComparer.OrdinalIgnoreCase)
            .Select(kv => new OutlookSignatureFile(kv.Key, kv.Value))
            .ToArray();
    }

    public static string ReadInlinedHtml(string path)
    {
        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            return "";
        var html = ReadText(path);
        var folder = Path.GetDirectoryName(path) ?? "";
        return InlineLocalImages(html, folder);
    }

    public static string InlineLocalImages(string html, string folder)
    {
        if (string.IsNullOrEmpty(html)) return html ?? "";
        html = ReplaceQuoted(html, @"(?i)(\b(?:src|background)\s*=\s*)(['""])([^'""]+)\2", folder);
        html = Regex.Replace(html, @"url\(\s*(['""]?)([^'""\)]+)\1\s*\)", match =>
        {
            var url = match.Groups[2].Value.Trim();
            var data = TryDataUri(folder, url);
            return data is null ? match.Value : "url('" + data + "')";
        }, RegexOptions.IgnoreCase);
        return html;
    }

    private static string ReplaceQuoted(string html, string pattern, string folder) =>
        Regex.Replace(html, pattern, match =>
        {
            var prefix = match.Groups[1].Value;
            var quote = match.Groups[2].Value;
            var url = match.Groups[3].Value.Trim();
            var data = TryDataUri(folder, url);
            return data is null ? match.Value : prefix + quote + data + quote;
        });

    private static string? TryDataUri(string folder, string url)
    {
        if (string.IsNullOrWhiteSpace(url)) return null;
        if (url.StartsWith("data:", StringComparison.OrdinalIgnoreCase) ||
            url.StartsWith("http:", StringComparison.OrdinalIgnoreCase) ||
            url.StartsWith("https:", StringComparison.OrdinalIgnoreCase) ||
            url.StartsWith("cid:", StringComparison.OrdinalIgnoreCase) ||
            url.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase))
            return null;

        string decoded;
        try { decoded = Uri.UnescapeDataString(url.Replace('/', Path.DirectorySeparatorChar)); }
        catch { decoded = url.Replace('/', Path.DirectorySeparatorChar); }

        var candidate = Path.IsPathRooted(decoded)
            ? decoded
            : Path.GetFullPath(Path.Combine(folder, decoded));
        if (!File.Exists(candidate)) return null;
        try
        {
            var bytes = File.ReadAllBytes(candidate);
            if (bytes.Length == 0) return null;
            return "data:" + MimeFromExtension(Path.GetExtension(candidate)) + ";base64," + Convert.ToBase64String(bytes);
        }
        catch
        {
            return null;
        }
    }

    public static string MimeFromExtension(string? extension)
    {
        var ext = (extension ?? "").Trim().TrimStart('.').ToLowerInvariant();
        return ext switch
        {
            "png" => "image/png",
            "gif" => "image/gif",
            "bmp" => "image/bmp",
            "svg" => "image/svg+xml",
            "webp" => "image/webp",
            "ico" => "image/x-icon",
            "tif" or "tiff" => "image/tiff",
            "jpg" or "jpeg" or "jpe" => "image/jpeg",
            _ => "application/octet-stream"
        };
    }

    private static string ReadText(string path)
    {
        var bytes = File.ReadAllBytes(path);
        if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
            return Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
        if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
            return Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2);
        try
        {
            return new UTF8Encoding(false, throwOnInvalidBytes: true).GetString(bytes);
        }
        catch
        {
            return Encoding.Latin1.GetString(bytes);
        }
    }
}
