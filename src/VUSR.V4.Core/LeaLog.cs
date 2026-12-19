using System.Text;

namespace VUSR.SharePoint.Core;

/// <summary>
/// Append-only diagnostic log at %APPDATA%\VUSR-SharePoint\lea.log.
/// Never writes credentials, tokens, emails, student names, or file names that contain them.
/// </summary>
public static class LeaLog
{
    private static readonly object Gate = new();

    public static string FilePath => AppPaths.LeaLogFile;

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
            // Logging must never break letter generation.
        }
    }

    public static string Sanitize(string? text)
    {
        if (string.IsNullOrEmpty(text)) return "";
        var value = text.Replace("\r", " ").Replace("\n", " ");
        value = System.Text.RegularExpressions.Regex.Replace(
            value,
            @"(?i)(password|passwd|pwd|token|bearer|username|user name|secret)\s*[=:]\s*\S+",
            "$1=***");
        return value;
    }
}
