using System.Drawing;
using System.Windows.Forms;

namespace VUSR.SharePoint.App;

/// <summary>Renders HTML the way an Outlook draft would, for Settings previews.</summary>
internal sealed class HtmlPreviewControl : UserControl
{
    private readonly WebBrowser _browser = new()
    {
        Dock = DockStyle.Fill,
        ScriptErrorsSuppressed = true,
        AllowWebBrowserDrop = false,
        IsWebBrowserContextMenuEnabled = false,
        WebBrowserShortcutsEnabled = false
    };

    public HtmlPreviewControl()
    {
        Dock = DockStyle.Fill;
        BackColor = Color.White;
        BorderStyle = BorderStyle.FixedSingle;
        Controls.Add(_browser);
    }

    public void SetHtml(string? html)
    {
        var text = html ?? "";
        try
        {
            if (_browser.Document is null)
            {
                _browser.DocumentText = text;
                return;
            }
            _browser.Document.OpenNew(true);
            _browser.Document.Write(text);
        }
        catch
        {
            try { _browser.DocumentText = text; }
            catch { /* preview is best-effort */ }
        }
    }
}
