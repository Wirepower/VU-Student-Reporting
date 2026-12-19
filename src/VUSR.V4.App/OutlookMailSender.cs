using System.Reflection;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>Late-bound Outlook COM. No interop assembly. Display() opens a draft; Send() calls MailItem.Send.</summary>
internal sealed class OutlookMailSender : IMailSender
{
    public void Display(MailDraft draft) => Deliver(draft, send: false);

    public void Send(MailDraft draft) => Deliver(draft, send: true);

    private static void Deliver(MailDraft draft, bool send)
    {
        ArgumentNullException.ThrowIfNull(draft);
        object? app = null;
        object? mail = null;
        try
        {
            var type = Type.GetTypeFromProgID("Outlook.Application");
            if (type is null)
                throw new MailUnavailableException(NotInstalledMessage);

            app = Activator.CreateInstance(type);
            if (app is null)
                throw new MailUnavailableException(NotInstalledMessage);

            mail = type.InvokeMember("CreateItem", BindingFlags.InvokeMethod, null, app, new object[] { 0 });
            if (mail is null)
                throw new MailUnavailableException(NotInstalledMessage);

            Set(mail, "To", draft.To ?? "");
            Set(mail, "CC", draft.Cc ?? "");
            Set(mail, "BCC", draft.Bcc ?? "");
            Set(mail, "Subject", draft.Subject ?? "");
            AddAttachments(mail, draft);
            if (draft.PreserveOutlookDefaultSignature)
            {
                // V3.2 displayed first so Outlook inserts its default signature, then prepended the body.
                mail.GetType().InvokeMember("Display", BindingFlags.InvokeMethod, null, mail, Array.Empty<object>());
                var existing = mail.GetType().InvokeMember("HTMLBody", BindingFlags.GetProperty, null, mail, null)?.ToString() ?? "";
                Set(mail, "HTMLBody", (draft.HtmlBody ?? "") + existing);
            }
            else
            {
                Set(mail, "HTMLBody", draft.HtmlBody ?? "");
                if (!send)
                    mail.GetType().InvokeMember("Display", BindingFlags.InvokeMethod, null, mail, Array.Empty<object>());
            }

            if (send)
                mail.GetType().InvokeMember("Send", BindingFlags.InvokeMethod, null, mail, Array.Empty<object>());
        }
        catch (MailUnavailableException)
        {
            throw;
        }
        catch (Exception ex)
        {
            throw new MailUnavailableException(send ? SendFailedMessage : NotInstalledMessage, ex);
        }
    }

    private const string NotInstalledMessage =
        "Microsoft Outlook is not installed or could not be started. The email was not opened and no attendance counters were changed.";

    private const string SendFailedMessage =
        "The email could not be sent through Outlook. A draft will be opened if possible.";

    private static void AddAttachments(object mail, MailDraft draft)
    {
        if (draft.AttachmentPaths is not { Count: > 0 }) return;
        var attachments = mail.GetType().InvokeMember("Attachments", BindingFlags.GetProperty, null, mail, null);
        foreach (var path in draft.AttachmentPaths)
        {
            if (string.IsNullOrWhiteSpace(path) || !System.IO.File.Exists(path)) continue;
            attachments!.GetType().InvokeMember("Add", BindingFlags.InvokeMethod, null, attachments, new object[] { path });
        }
    }

    private static void Set(object target, string property, object value) =>
        target.GetType().InvokeMember(property, BindingFlags.SetProperty, null, target, new[] { value });
}
