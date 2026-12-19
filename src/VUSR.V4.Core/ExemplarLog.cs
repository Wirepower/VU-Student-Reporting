using System.Text;

namespace VUSR.SharePoint.Core;

/// <summary>
/// Append-only diagnostic log at %APPDATA%\VUSR-SharePoint\exemplar.log.
/// Never writes credentials, tokens, emails, or student names.
/// </summary>
public static class ExemplarLog
{
    private static readonly object Gate = new();

    public static string FilePath => AppPaths.ExemplarLogFile;

    public static void Write(string message)
    {
        if (string.IsNullOrWhiteSpace(message)) return;
        var line = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + Sanitize(message).TrimEnd() + Environment.NewLine;
        try
        {
            var dir = Path.GetDirectoryName(FilePath);
            if (!string.IsNullOrEmpty(dir))
                Directory.CreateDirectory(dir);
            lock (Gate)
                File.AppendAllText(FilePath, line, Encoding.UTF8);
        }
        catch
        {
            // Logging must never break login or lookup.
        }
    }

    /// <summary>Strip CR/LF and anything that looks like a secret assignment.</summary>
    public static string Sanitize(string? text)
    {
        if (string.IsNullOrEmpty(text)) return "";
        var value = text.Replace("\r", " ").Replace("\n", " ");
        value = System.Text.RegularExpressions.Regex.Replace(
            value,
            @"(?i)(password|passwd|pwd|token|bearer|username|user name)\s*[=:]\s*\S+",
            "$1=***");
        return value;
    }

    public static string Preview(string? text, int maxChars = 500)
    {
        var value = Sanitize(text);
        if (value.Length <= maxChars) return value;
        return value[..maxChars];
    }
}
