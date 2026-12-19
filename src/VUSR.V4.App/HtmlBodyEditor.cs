using System.Drawing;
using System.Text.Json;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>
/// WYSIWYG email-body editor. Prefers WebView2 contentEditable, and falls back to
/// WebBrowser designMode when the WebView2 runtime is missing. Saving returns clean
/// HTML compatible with existing templates.
/// </summary>
internal sealed class HtmlBodyEditor : UserControl
{
    private readonly Panel _canvas = new() { Dock = DockStyle.Fill, BackColor = Color.White };
    private readonly TextBox _source = new()
    {
        Multiline = true,
        ScrollBars = ScrollBars.Both,
        Font = new Font("Consolas", 9f),
        BorderStyle = BorderStyle.FixedSingle,
        Dock = DockStyle.Fill,
        WordWrap = false,
        Visible = false
    };
    private readonly CheckBox _editHtml = new() { AutoSize = true, Text = "Edit HTML", Padding = new Padding(8, 4, 0, 0) };
    private readonly ComboBox _fontSize = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 90, FlatStyle = FlatStyle.System };
    private WebView2? _webView;
    private WebBrowser? _browser;
    private bool _webViewReady;
    private bool _suppress;
    private string _html = "";
    private string _pendingHtml = "";
    private readonly System.Windows.Forms.Timer _changeTimer = new() { Interval = 250 };

    public event EventHandler? HtmlChanged;

    public HtmlBodyEditor()
    {
        Dock = DockStyle.Fill;
        BackColor = Color.White;
        var toolbar = BuildToolbar();
        _source.TextChanged += (_, _) =>
        {
            if (_suppress || !_source.Visible) return;
            _html = EmailHtml.Clean(_source.Text);
            ScheduleChange();
        };
        _editHtml.CheckedChanged += (_, _) => ToggleSource();
        _changeTimer.Tick += (_, _) =>
        {
            _changeTimer.Stop();
            if (!_source.Visible)
                PullHtmlFromSurface();
            HtmlChanged?.Invoke(this, EventArgs.Empty);
        };

        Controls.Add(_canvas);
        Controls.Add(toolbar);
        _canvas.Controls.Add(_source);
        HandleCreated += (_, _) => StartEngine();
        Disposed += (_, _) =>
        {
            _changeTimer.Stop();
            _changeTimer.Dispose();
        };
    }

    public string Html
    {
        get
        {
            if (_source.Visible)
                _html = EmailHtml.Clean(_source.Text);
            else
                PullHtmlFromSurface();
            return _html;
        }
        set => SetHtml(value);
    }

    public void SetHtml(string? html)
    {
        _html = EmailHtml.Clean(html);
        _pendingHtml = _html;
        _suppress = true;
        try
        {
            if (_source.Visible)
                _source.Text = _html;
            else
                LoadSurface(_html);
        }
        finally
        {
            _suppress = false;
        }
    }

    public void Insert(EmailPlaceholder item)
    {
        if (item.IsHtmlTip && !_source.Visible)
        {
            ApplyHtmlTip(item.Token);
            return;
        }
        InsertText(item.Token);
    }

    public void InsertText(string text)
    {
        if (string.IsNullOrEmpty(text)) return;
        if (_source.Visible)
        {
            var start = _source.SelectionStart;
            _source.SelectedText = text;
            _source.Focus();
            _source.SelectionStart = start + text.Length;
            _source.SelectionLength = 0;
            return;
        }

        if (_webViewReady && _webView?.CoreWebView2 is not null)
        {
            _ = _webView.ExecuteScriptAsync(
                "document.execCommand('insertText', false, " + JsonSerializer.Serialize(text) + ");");
            ScheduleChange();
            _webView.Focus();
            return;
        }

        if (BrowserPaste(EmailHtml.EncodeText(text)))
        {
            ScheduleChange();
            _browser!.Focus();
        }
    }

    private void ApplyHtmlTip(string token)
    {
        if (token.StartsWith("<br", StringComparison.OrdinalIgnoreCase))
            Exec("insertHTML", "<br>");
        else if (token.StartsWith("<b", StringComparison.OrdinalIgnoreCase))
            Exec("bold");
        else if (token.StartsWith("<i", StringComparison.OrdinalIgnoreCase))
            Exec("italic");
        else if (token.StartsWith("<u", StringComparison.OrdinalIgnoreCase))
            Exec("underline");
        else if (token.StartsWith("<p", StringComparison.OrdinalIgnoreCase))
            Exec("insertParagraph");
        else if (token.StartsWith("<a", StringComparison.OrdinalIgnoreCase))
            CreateLink();
        else
            InsertText(token);
    }

    private Control BuildToolbar()
    {
        var bar = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            WrapContents = true,
            Padding = new Padding(0, 0, 0, 4)
        };
        bar.Controls.Add(ToolButton("Bold", () => Exec("bold")));
        bar.Controls.Add(ToolButton("Italic", () => Exec("italic")));
        bar.Controls.Add(ToolButton("Underline", () => Exec("underline")));
        bar.Controls.Add(ToolButton("Colour", ChooseColour));
        bar.Controls.Add(ToolButton("Highlight", ChooseHighlight));
        _fontSize.Items.AddRange(new object[] { "Size 10", "Size 12", "Size 14", "Size 18", "Size 24" });
        _fontSize.SelectedIndex = 1;
        _fontSize.SelectedIndexChanged += (_, _) =>
        {
            if (_suppress) return;
            var size = _fontSize.SelectedIndex switch { 0 => "2", 2 => "4", 3 => "5", 4 => "6", _ => "3" };
            Exec("fontSize", size);
        };
        bar.Controls.Add(_fontSize);
        bar.Controls.Add(ToolButton("Bullets", () => Exec("insertUnorderedList")));
        bar.Controls.Add(ToolButton("Numbered", () => Exec("insertOrderedList")));
        bar.Controls.Add(ToolButton("Link", CreateLink));
        bar.Controls.Add(_editHtml);
        return bar;
    }

    private static Button ToolButton(string text, Action click)
    {
        var button = new Button
        {
            Text = text,
            AutoSize = true,
            Height = 28,
            MinimumSize = new Size(28, 28),
            Margin = new Padding(0, 0, 4, 2),
            FlatStyle = FlatStyle.System
        };
        button.Click += (_, _) => click();
        return button;
    }

    private void StartEngine()
    {
        if (_webView is not null || _browser is not null) return;
        try
        {
            _webView = new WebView2 { Dock = DockStyle.Fill, DefaultBackgroundColor = Color.White };
            _canvas.Controls.Add(_webView);
            _webView.BringToFront();
            BeginInitWebView();
        }
        catch
        {
            UseBrowser();
        }
    }

    private async void BeginInitWebView()
    {
        try
        {
            await _webView!.EnsureCoreWebView2Async(null).ConfigureAwait(true);
            var core = _webView.CoreWebView2;
            core.Settings.AreDefaultContextMenusEnabled = true;
            core.Settings.AreDevToolsEnabled = false;
            core.Settings.IsStatusBarEnabled = false;
            core.Settings.AreHostObjectsAllowed = false;
            core.WebMessageReceived += (_, args) =>
            {
                if (_suppress) return;
                var raw = args.TryGetWebMessageAsString();
                if (raw is not null)
                {
                    _html = EmailHtml.Clean(raw);
                    ScheduleChange();
                }
            };
            core.NavigationCompleted += (_, _) =>
            {
                _webViewReady = true;
                _ = core.ExecuteScriptAsync(EditorScript());
                if (!string.IsNullOrEmpty(_pendingHtml))
                    _ = core.ExecuteScriptAsync("document.body.innerHTML = " + JsonSerializer.Serialize(_pendingHtml) + ";");
            };
            core.NavigateToString(EmailHtml.EditorDocument(_pendingHtml));
        }
        catch
        {
            UseBrowser();
        }
    }

    private void UseBrowser()
    {
        _webViewReady = false;
        if (_webView is not null)
        {
            _canvas.Controls.Remove(_webView);
            try { _webView.Dispose(); } catch { /* ignore */ }
            _webView = null;
        }
        if (_browser is not null) return;
        _browser = new WebBrowser
        {
            Dock = DockStyle.Fill,
            ScriptErrorsSuppressed = true,
            AllowWebBrowserDrop = false,
            IsWebBrowserContextMenuEnabled = true,
            WebBrowserShortcutsEnabled = true
        };
        _browser.DocumentCompleted += (_, _) =>
        {
            try
            {
                var doc = _browser.Document;
                if (doc is null) return;
                try { doc.ExecCommand("LiveResize", false, true); } catch { /* optional */ }
                if (doc.Body is not null)
                    doc.Body.SetAttribute("contenteditable", "true");
                TrySetDesignMode(doc, true);
                HookBrowserKeys(doc);
            }
            catch { /* design mode is best-effort */ }
        };
        _canvas.Controls.Add(_browser);
        _browser.BringToFront();
        LoadBrowser(_pendingHtml);
    }

    private void LoadSurface(string html)
    {
        if (_webViewReady && _webView?.CoreWebView2 is not null)
        {
            _ = _webView.ExecuteScriptAsync("document.body.innerHTML = " + JsonSerializer.Serialize(html) + ";");
            return;
        }
        if (_webView is not null && !_webViewReady)
        {
            _pendingHtml = html;
            return;
        }
        LoadBrowser(html);
    }

    private void LoadBrowser(string html)
    {
        if (_browser is null) return;
        var document = EmailHtml.EditorDocument(html);
        try
        {
            if (_browser.Document is null)
                _browser.DocumentText = document;
            else
            {
                _browser.Document.OpenNew(true);
                _browser.Document.Write(document);
            }
        }
        catch
        {
            try { _browser.DocumentText = document; } catch { /* ignore */ }
        }
    }

    private void HookBrowserKeys(HtmlDocument doc)
    {
        doc.Body!.KeyDown += (_, e) =>
        {
            if (e.KeyPressedCode == (int)Keys.Enter)
            {
                if (BrowserPaste("<br>"))
                    e.ReturnValue = false;
            }
        };
        doc.Body.KeyUp += (_, _) => ScheduleChange();
        doc.Body.MouseUp += (_, _) => ScheduleChange();
    }

    private void PullHtmlFromSurface()
    {
        if (_webViewReady && _webView?.CoreWebView2 is not null)
        {
            // HTML is kept current by the input web message; do not Wait on the UI thread.
            return;
        }

        try
        {
            var inner = _browser?.Document?.Body?.InnerHtml;
            if (inner is not null)
                _html = EmailHtml.Clean(inner);
        }
        catch { /* keep last cached html */ }
    }

    private void Exec(string command, string? value = null)
    {
        if (_source.Visible) return;
        if (_webViewReady && _webView?.CoreWebView2 is not null)
        {
            var arg = value is null ? "null" : JsonSerializer.Serialize(value);
            var cmd = command == "insertHTML"
                ? "document.execCommand('insertHTML', false, " + arg + ");"
                : "document.execCommand(" + JsonSerializer.Serialize(command) + ", false, " + arg + ");";
            _ = _webView.ExecuteScriptAsync(cmd);
            _webView.Focus();
            ScheduleChange();
            return;
        }

        var doc = _browser?.Document;
        if (doc is null) return;
        try
        {
            if (command == "insertHTML")
                BrowserPaste(value ?? "");
            else
                doc.ExecCommand(command, false, value!);
        }
        catch { /* command support varies */ }
        _browser!.Focus();
        ScheduleChange();
    }

    private void ChooseColour()
    {
        using var dialog = new ColorDialog { FullOpen = true };
        if (dialog.ShowDialog(this) == DialogResult.OK)
            Exec("foreColor", ColorTranslator.ToHtml(dialog.Color));
    }

    private void ChooseHighlight()
    {
        using var dialog = new ColorDialog { FullOpen = true };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        var html = ColorTranslator.ToHtml(dialog.Color);
        if (_webViewReady)
            Exec("hiliteColor", html);
        else
            Exec("backColor", html);
    }

    private void CreateLink()
    {
        var url = Prompt("Link address", "Enter the web address (for example https://www.example.com):", "https://");
        if (string.IsNullOrWhiteSpace(url)) return;
        Exec("createLink", url.Trim());
    }

    private static string? Prompt(string title, string message, string initial)
    {
        using var form = new Form
        {
            Text = title,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            StartPosition = FormStartPosition.CenterParent,
            ClientSize = new Size(440, 130),
            MaximizeBox = false,
            MinimizeBox = false,
            ShowInTaskbar = false
        };
        UiTheme.ApplyFormDefaults(form);
        var label = new Label { Text = message, AutoSize = true, Location = new Point(12, 12), MaximumSize = new Size(416, 0) };
        var box = new TextBox { Text = initial, Location = new Point(12, 50), Width = 416 };
        var ok = UiTheme.PrimaryButton("OK");
        ok.DialogResult = DialogResult.OK;
        ok.Location = new Point(228, 86);
        ok.Width = 96;
        var cancel = UiTheme.SecondaryButton("Cancel");
        cancel.DialogResult = DialogResult.Cancel;
        cancel.Location = new Point(332, 86);
        cancel.Width = 96;
        form.Controls.AddRange(new Control[] { label, box, ok, cancel });
        form.AcceptButton = ok;
        form.CancelButton = cancel;
        SrDpi.Manage(form);   // 4.0.0 (6 Dec 9:21am): scaled with the screen by SrDpi
        return form.ShowDialog() == DialogResult.OK ? box.Text : null;
    }

    private void ToggleSource()
    {
        if (_editHtml.Checked)
        {
            PullHtmlFromSurface();
            _suppress = true;
            _source.Text = _html;
            _suppress = false;
            _source.Visible = true;
            _source.BringToFront();
            if (_webView is not null) _webView.Visible = false;
            if (_browser is not null) _browser.Visible = false;
            _source.Focus();
        }
        else
        {
            _html = EmailHtml.Clean(_source.Text);
            _source.Visible = false;
            if (_webView is not null) _webView.Visible = true;
            if (_browser is not null) _browser.Visible = true;
            LoadSurface(_html);
            ScheduleChange();
        }
    }

    private void ScheduleChange()
    {
        if (_suppress) return;
        _changeTimer.Stop();
        _changeTimer.Start();
    }

    private static string EditorScript() =>
        """
        (function(){
          document.addEventListener('keydown', function(e){
            if ((e.key === 'Enter' || e.keyCode === 13) && !e.shiftKey) {
              e.preventDefault();
              document.execCommand('insertLineBreak') || document.execCommand('insertHTML', false, '<br>');
            }
          });
          document.addEventListener('input', function(){
            try { chrome.webview.postMessage(document.body.innerHTML); } catch { /* keep the HTML already stored when the page cannot post it */ }
          });
        })();
        """;

    private bool BrowserPaste(string html)
    {
        var doc = _browser?.Document;
        if (doc?.DomDocument is null) return false;
        try
        {
            var selection = GetCom(doc.DomDocument, "selection");
            if (selection is null) return false;
            var range = InvokeCom(selection, "createRange");
            if (range is null) return false;
            InvokeCom(range, "pasteHTML", html);
            return true;
        }
        catch
        {
            return false;
        }
    }

    private static void TrySetDesignMode(HtmlDocument doc, bool on)
    {
        try
        {
            var type = doc.DomDocument.GetType();
            type.InvokeMember("designMode", System.Reflection.BindingFlags.SetProperty, null, doc.DomDocument, new object[] { on ? "On" : "Off" });
        }
        catch { /* contenteditable may already be on */ }
    }

    private static object? GetCom(object target, string property) =>
        target.GetType().InvokeMember(property, System.Reflection.BindingFlags.GetProperty, null, target, null);

    private static object? InvokeCom(object target, string method, params object[] args) =>
        target.GetType().InvokeMember(method, System.Reflection.BindingFlags.InvokeMethod, null, target, args);
}
