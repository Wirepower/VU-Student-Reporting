using System.Net.Mail;
using System.Text.RegularExpressions;

namespace VUSR.SharePoint.Core;

/// <summary>Parse, validate and merge semicolon-separated email address lists (CC fields).</summary>
public static class EmailAddressList
{
    private static readonly Regex TokenSplit = new(@"[;]+", RegexOptions.Compiled);

    public static IReadOnlyList<string> Split(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return Array.Empty<string>();
        return TokenSplit.Split(text)
            .Select(s => s.Trim())
            .Where(s => s.Length > 0)
            .ToArray();
    }

    public static string Normalize(string? text) => string.Join("; ", Split(text));

    public static string Merge(params string?[] parts)
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var list = new List<string>();
        foreach (var part in parts)
        {
            foreach (var address in Split(part))
            {
                if (seen.Add(address))
                    list.Add(address);
            }
        }
        return string.Join("; ", list);
    }

    public static bool TryValidate(string? text, out string? error)
    {
        error = null;
        var items = Split(text);
        foreach (var item in items)
        {
            if (!IsValidAddress(item))
            {
                error = "This is not a valid email address: " + item +
                        ". Use one or more addresses separated by semicolons.";
                return false;
            }
        }
        return true;
    }

    public static bool IsValidAddress(string? address)
    {
        if (string.IsNullOrWhiteSpace(address)) return false;
        var value = address.Trim();
        if (value.IndexOfAny(new[] { ' ', ',', '<', '>', '\r', '\n', '\t' }) >= 0)
            return false;
        try
        {
            var parsed = new MailAddress(value);
            var host = parsed.Host ?? "";
            return parsed.Address.Contains('@', StringComparison.Ordinal) && host.Contains('.', StringComparison.Ordinal);
        }
        catch
        {
            return false;
        }
    }
}
