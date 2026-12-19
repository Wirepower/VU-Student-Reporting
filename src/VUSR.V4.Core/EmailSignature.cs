using System.Net;
using System.Text;

namespace VUSR.SharePoint.Core;

public enum EmailSignatureMode
{
    /// <summary>V3.2 default: JPEG banner appended as a base64 image at 90% width, plus the version text.</summary>
    Image,
    /// <summary>A global Outlook HTML signature imported once under Settings and stored in SAR_Assets.</summary>
    Outlook,
    /// <summary>Do not append a signature; Outlook Display-first keeps the default Outlook signature.</summary>
    None
}

public sealed class EmailSignatureChoice
{
    public EmailSignatureMode Mode { get; init; } = EmailSignatureMode.Image;
    public byte[]? ImageBytes { get; init; }
    public string? OutlookHtml { get; init; }
    public string? OutlookName { get; init; }
    public string VersionText { get; init; } = "";
}

/// <summary>
/// Global email signature (same for every teacher). Chosen once under the Settings
/// password and stored centrally in SAR_Assets / SAR_Settings, or the local test-mode stand-in.
/// Only one signature is ever appended, so drafts never get both an app signature and a second one.
/// </summary>
public static class EmailSignature
{
    public const string HtmlFileName = "imported-outlook-signature.htm";
    public const string ModeField = "SignatureMode";
    public const string NameField = "ImportedSignatureName";

    public static EmailSignatureMode ParseMode(string? text)
    {
        // 2.0.0 (Frank, 17 Nov 2026 7:49pm): nothing saved means the person's own Outlook signature (None), never a preset banner.
        if (string.IsNullOrWhiteSpace(text)) return EmailSignatureMode.None;
        if (string.Equals(text, "Outlook", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(text, "Imported", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(text, "ImportedOutlook", StringComparison.OrdinalIgnoreCase))
            return EmailSignatureMode.Outlook;
        if (string.Equals(text, "None", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(text, "Off", StringComparison.OrdinalIgnoreCase))
            return EmailSignatureMode.None;
        return EmailSignatureMode.Image;
    }

    public static string ToStorage(EmailSignatureMode mode) => mode switch
    {
        EmailSignatureMode.Outlook => "Outlook",
        EmailSignatureMode.None => "None",
        _ => "Image"
    };

    /// <summary>
    /// Appends at most one signature. When the mode is None (or Outlook is chosen but no HTML
    /// has been imported) the body is left unchanged and PreserveOutlookDefault is true so the
    /// draft can Display first and keep Outlook's own signature.
    /// </summary>
    public static (string Html, bool PreserveOutlookDefault) Apply(string? body, EmailSignatureChoice? choice)
    {
        var html = body ?? "";
        choice ??= new EmailSignatureChoice { Mode = EmailSignatureMode.None };
        if (choice.Mode == EmailSignatureMode.Outlook && !string.IsNullOrWhiteSpace(choice.OutlookHtml))
        {
            html += "<br><br>" + choice.OutlookHtml;
            if (!string.IsNullOrWhiteSpace(choice.VersionText))
                html += "<br>" + choice.VersionText;
            return (html, false);
        }

        if (choice.Mode == EmailSignatureMode.Image)
        {
            html = EmailTemplateEngine.AppendSignatureAndVersion(html, choice.ImageBytes, choice.VersionText);
            return (html, false);
        }

        return (html, true);
    }

    public static string PreviewDocument(string? subject, string? bodyHtml, EmailSignatureChoice? choice)
    {
        var (html, _) = Apply(bodyHtml, choice);
        var subj = WebUtility.HtmlEncode(subject ?? "");
        var builder = new StringBuilder();
        builder.Append("<!DOCTYPE html><html><head><meta charset='utf-8'></head>");
        builder.Append("<body style=\"font-family:Calibri,Arial,sans-serif;font-size:12pt;margin:12px\">");
        builder.Append("<div style=\"margin-bottom:12px\"><b>Subject:</b> ").Append(subj).Append("</div>");
        builder.Append("<hr>");
        builder.Append(html);
        builder.Append("</body></html>");
        return builder.ToString();
    }

    public static async Task<EmailSignatureChoice> LoadChoiceAsync(
        ISiteStore store,
        AppSettings? settings,
        string versionText,
        CancellationToken cancellationToken = default)
    {
        var mode = settings is not null ? ParseMode(settings.SignatureMode) : EmailSignatureMode.None;
        var name = settings?.ImportedSignatureName;
        try
        {
            if (await store.ExistsAsync(SharePointSchema.Settings, cancellationToken).ConfigureAwait(false))
            {
                var items = await store.GetItemsAsync(SharePointSchema.Settings, cancellationToken).ConfigureAwait(false);
                if (items.Count > 0)
                {
                    if (items[0].TryGetValue(ModeField, out var modeValue) &&
                        !string.IsNullOrWhiteSpace(modeValue?.ToString()))
                        mode = ParseMode(modeValue!.ToString());
                    if (items[0].TryGetValue(NameField, out var nameValue) &&
                        !string.IsNullOrWhiteSpace(nameValue?.ToString()))
                        name = nameValue!.ToString();
                }
            }
        }
        catch
        {
            // Use the local settings copy when the list or column is not there yet.
        }

        byte[]? image = null;
        string? html = null;
        try { image = await EmailDirectory.LoadSignatureAsync(store, cancellationToken).ConfigureAwait(false); }
        catch { /* no image stored */ }
        try
        {
            var file = await store.TryReadLibraryFileAsync(
                SharePointSchema.AssetsLibrary, HtmlFileName, cancellationToken).ConfigureAwait(false);
            if (file?.Content is { Length: > 0 })
                html = Encoding.UTF8.GetString(file.Content);
        }
        catch { /* no imported HTML stored */ }

        return new EmailSignatureChoice
        {
            Mode = mode,
            ImageBytes = image,
            OutlookHtml = html,
            OutlookName = name,
            VersionText = versionText ?? ""
        };
    }

    public static async Task SaveChoiceAsync(
        ISiteStore store,
        AppSettings settings,
        EmailSignatureMode mode,
        string? outlookName,
        string? outlookHtml,
        CancellationToken cancellationToken = default)
    {
        settings.SignatureMode = ToStorage(mode);
        settings.ImportedSignatureName = outlookName ?? "";

        if (outlookHtml is not null)
        {
            if (!await store.ExistsAsync(SharePointSchema.AssetsLibrary, cancellationToken).ConfigureAwait(false))
            {
                var lib = SharePointSchema.Libraries.FirstOrDefault(l => l.Title == SharePointSchema.AssetsLibrary);
                if (lib is not null)
                    await store.CreateLibraryAsync(lib, cancellationToken).ConfigureAwait(false);
            }
            await store.SaveLibraryFileAsync(
                SharePointSchema.AssetsLibrary,
                HtmlFileName,
                Encoding.UTF8.GetBytes(outlookHtml),
                cancellationToken).ConfigureAwait(false);
        }

        try
        {
            if (await store.ExistsAsync(SharePointSchema.Settings, cancellationToken).ConfigureAwait(false))
            {
                var items = await store.GetItemsAsync(SharePointSchema.Settings, cancellationToken).ConfigureAwait(false);
                if (items.Count > 0 && items[0].TryGetValue("ID", out var id) && id is not null)
                {
                    await store.UpdateItemFieldsAsync(SharePointSchema.Settings, id, new Dictionary<string, object?>
                    {
                        [ModeField] = ToStorage(mode),
                        [NameField] = outlookName ?? ""
                    }, cancellationToken).ConfigureAwait(false);
                }
            }
        }
        catch
        {
            // Older SAR_Settings lists may not have these columns yet; the mode is still in settings.json.
        }
    }
}

/// <summary>Sample student used by the Settings preview panes (not real student data).</summary>
public static class EmailPreviewSample
{
    public static StudentProfile Student { get; } = new()
    {
        StudentId = "0000000",
        GivenName = "Alex",
        FamilyName = "Example",
        PersonalEmail = "alex.example@example.test",
        EmployerGivenName = "Sam",
        EmployerSurname = "Employer",
        EmployerName = "Example Employer",
        EmployerEmail = "employer@example.test",
        BlockGroupCode = "TEST",
        Course = "UEE30820"
    };

    public static LeaEmailValues LeaValues(LeaEmailKind kind) => new()
    {
        GivenName = Student.GivenName,
        FamilyName = Student.FamilyName,
        StudentId = Student.StudentId,
        TeacherName = "Test Teacher",
        Assessment = kind == LeaEmailKind.Lep
            ? "Licenced Electrician's Practical (LEP) Assessment"
            : "Safe Working Practice (SWP) and Licenced Electrician's Theory (LET) Assessment",
        Outstanding = "• UEEEL0012 Electrical concepts<br>• Profiling below 85%",
        Date = new DateTime(DateTime.Today.Year, 11, 13)
    };

    public static NoticeInput Notice(string subject, string versionText) => new()
    {
        Subject = subject,
        TeacherName = "Test Teacher",
        TeacherEmail = "teacher@example.test",
        ReportingDateText = "13/11/" + DateTime.Today.Year,
        VersionText = versionText
    };
}
