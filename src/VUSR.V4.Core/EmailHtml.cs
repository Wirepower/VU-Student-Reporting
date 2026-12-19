using System.Net;
using System.Text.RegularExpressions;

namespace VUSR.SharePoint.Core;

/// <summary>Cleans and round-trips email template HTML for the WYSIWYG editor and existing templates.</summary>
public static class EmailHtml
{
    private static readonly Regex BodyInner = new(
        @"<body\b[^>]*>(.*)</body>",
        RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant);

    private static readonly Regex ScriptBlock = new(
        @"<script\b[^>]*>.*?</script>",
        RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant);

    private static readonly Regex StyleBlock = new(
        @"<style\b[^>]*>.*?</style>",
        RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant);

    private static readonly Regex HtmlComment = new(
        @"<!--.*?-->",
        RegexOptions.Singleline | RegexOptions.CultureInvariant);

    private static readonly Regex EventAttr = new(
        @"\s+on[a-z]+\s*=\s*(""[^""]*""|'[^']*'|[^\s>]+)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    private static readonly Regex EditorAttr = new(
        @"\s+(contenteditable|designmode)\s*=\s*(""[^""]*""|'[^']*'|[^\s>]+)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    public static string ExtractBody(string? html)
    {
        if (string.IsNullOrWhiteSpace(html)) return "";
        var text = html.Trim();
        var match = BodyInner.Match(text);
        return match.Success ? match.Groups[1].Value.Trim() : text;
    }

    /// <summary>
    /// Stores a fragment compatible with existing templates: body inner HTML only,
    /// without scripts, event handlers or editor attributes.
    /// </summary>
    public static string Clean(string? html)
    {
        var text = ExtractBody(html);
        text = ScriptBlock.Replace(text, "");
        text = StyleBlock.Replace(text, "");
        text = HtmlComment.Replace(text, "");
        text = EventAttr.Replace(text, "");
        text = EditorAttr.Replace(text, "");
        return text.Trim();
    }

    public static string EditorDocument(string? bodyHtml)
    {
        var body = Clean(bodyHtml);
        return
            "<!DOCTYPE html><html><head>" +
            "<meta http-equiv=\"X-UA-Compatible\" content=\"IE=edge\" />" +
            "<meta charset=\"utf-8\" />" +
            "<style>html,body{margin:0;padding:8px;font-family:'Segoe UI',Arial,sans-serif;font-size:11pt;}body{min-height:120px;}</style>" +
            "</head><body contenteditable=\"true\">" + body + "</body></html>";
    }

    public static string EncodeText(string? text) => WebUtility.HtmlEncode(text ?? "");
}
