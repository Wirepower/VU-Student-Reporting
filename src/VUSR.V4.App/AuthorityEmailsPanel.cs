using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

internal sealed class AuthorityEmailsPanel : UserControl
{
    private readonly AppSession _session;
    private readonly ComboBox _kind = new() { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
    private readonly TextBox _subject = new() { BorderStyle = BorderStyle.FixedSingle, Dock = DockStyle.Fill };
    private readonly TextBox _cc = new() { BorderStyle = BorderStyle.FixedSingle, Dock = DockStyle.Fill };
    private readonly HtmlBodyEditor _body = new();
    private readonly HtmlPreviewControl _preview = new();
    private readonly PlaceholderHelpList _placeholders = new(EmailPlaceholders.AuthorityWithBooking);
    // 3.0.0 L: edits are captured into the template that is shown, never the one just picked (the old switching bug).
    private readonly AuthorityTemplateEdits _edits = new();
    private bool _loading;

    public AuthorityEmailsPanel(AppSession session)
    {
        _session = session;
        Dock = DockStyle.Fill;
        BackColor = Color.White;
        Padding = new Padding(12);

        _kind.Items.Add("SWP / LET — used when only Safe Working Practice (SWP) and Licenced Electrician's Theory (LET) is ticked");
        _kind.Items.Add("LEP — used when Licenced Electrician's Practical (LEP) is ticked, even if SWP/LET is also ticked");
        _kind.Items.Add("Outstanding — used when Email outstanding is sent from Authority to Sit applications");
        _kind.SelectedIndex = 0;
        _kind.SelectedIndexChanged += (_, _) =>
        {
            if (_loading) return;
            Show(_edits.SwitchTo(CurrentKind, _subject.Text, _body.Html, _cc.Text));
        };
        _subject.TextChanged += (_, _) => { if (!_loading) RefreshPreview(); };
        _body.HtmlChanged += (_, _) => { if (!_loading) RefreshPreview(); };
        _placeholders.InsertRequested += (_, item) => _body.Insert(item);

        var restore = UiTheme.SecondaryButton("Restore default");
        restore.AutoSize = true;
        restore.Click += async (_, _) => await RestoreDefaultAsync();
        var setDefault = UiTheme.SecondaryButton("Set as default");
        setDefault.AutoSize = true;
        setDefault.Enabled = session.Host.CanUseOwnerScreens();
        setDefault.Click += async (_, _) => await SetAsDefaultAsync();
        var original = UiTheme.SecondaryButton("Restore original");
        original.AutoSize = true;
        original.Click += (_, _) => { _edits.Set(LeaEmailTemplates.Default(CurrentKind)); Show(_edits.Show(CurrentKind)); };

        var top = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 2, Padding = new Padding(0, 0, 0, 4) };
        top.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 160));
        top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        var intro = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(720, 0),
            Padding = new Padding(0, 0, 0, 8),
            Text = "These templates are used by Email Authority to Sit letter and by Email outstanding on Authority to Sit applications. " +
                   "Write the email as it will be seen. Placeholders appear as [tags]; click one on the right to insert it at the cursor. " +
                   "Restore default uses this organisation's saved default (Set as default), or the original wording when none is saved. Restore original always uses the original wording. Optional CC is semicolon-separated. " +
                   "Preview fills a sample student and the global email signature. " +
                   "The draft still opens in Outlook as Display only, with the PDF attached. Save on this Settings screen stores them."
        };
        top.Controls.Add(intro, 0, 0);
        top.SetColumnSpan(intro, 2);
        top.Controls.Add(new Label { Text = "Template", AutoSize = true, Padding = new Padding(0, 6, 8, 0) }, 0, 1);
        top.Controls.Add(_kind, 1, 1);
        top.Controls.Add(new Label { Text = "Subject", AutoSize = true, Padding = new Padding(0, 8, 8, 0) }, 0, 2);
        top.Controls.Add(_subject, 1, 2);
        top.Controls.Add(new Label { Text = "CC (optional)", AutoSize = true, Padding = new Padding(0, 8, 8, 0) }, 0, 3);
        top.Controls.Add(_cc, 1, 3);
        var restoreRow = new FlowLayoutPanel { AutoSize = true, Padding = new Padding(0, 6, 0, 4) };
        restoreRow.Controls.Add(restore);
        restoreRow.Controls.Add(setDefault);
        restoreRow.Controls.Add(original);
        top.Controls.Add(restoreRow, 1, 4);
        top.Controls.Add(new Label { AutoSize = true, Text = "HTML body", Padding = new Padding(0, 4, 0, 2) }, 0, 5);
        if (top.GetControlFromPosition(0, 5) is { } htmlLabel) top.SetColumnSpan(htmlLabel, 2);

        var split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Orientation = Orientation.Horizontal,
            SplitterDistance = 160,
            Panel1MinSize = 80,
            Panel2MinSize = 80
        };
        var bodyHost = new Panel { Dock = DockStyle.Fill };
        var placeholderHost = new Panel { Dock = DockStyle.Right, Width = 240, Padding = new Padding(8, 0, 0, 0) };
        placeholderHost.Controls.Add(_placeholders);
        bodyHost.Controls.Add(_body);
        bodyHost.Controls.Add(placeholderHost);
        split.Panel1.Controls.Add(bodyHost);
        var previewHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(0, 4, 0, 0) };
        previewHost.Controls.Add(_preview);
        previewHost.Controls.Add(new Label { Text = "Preview (sample student)", AutoSize = true, Dock = DockStyle.Top, Padding = new Padding(0, 0, 0, 2) });
        split.Panel2.Controls.Add(previewHost);

        Controls.Add(split);
        Controls.Add(top);
        ShownLoad();
    }

    private async void ShownLoad()
    {
        foreach (var kind in new[] { LeaEmailKind.SwpLet, LeaEmailKind.Lep, LeaEmailKind.Outstanding })
        {
            try { _edits.Set(await LeaEmailTemplateStore.LoadAsync(_session.Store, kind)); }
            catch { _edits.Set(LeaEmailTemplates.Default(kind)); }
        }
        Show(_edits.Show(CurrentKind));
    }

    public async Task SaveAsync()
    {
        _edits.Capture(_subject.Text, _body.Html, _cc.Text);
        foreach (var t in _edits.All)
            if (!EmailAddressList.TryValidate(t.Cc, out var error)) throw new InvalidOperationException(error);
        foreach (var t in _edits.All) await LeaEmailTemplateStore.SaveAsync(_session.Store, t);
    }

    public void RefreshSignaturePreview() => RefreshPreview();

    private LeaEmailKind CurrentKind => _kind.SelectedIndex == 2 ? LeaEmailKind.Outstanding : _kind.SelectedIndex == 1 ? LeaEmailKind.Lep : LeaEmailKind.SwpLet;

    private void Show(LeaEmailTemplate t)
    {
        _loading = true;
        try
        {
            _subject.Text = t.Subject;
            _body.Html = t.HtmlBody;
            _cc.Text = t.Cc ?? "";
            RefreshPreview();
        }
        finally { _loading = false; }
    }

    private async Task RestoreDefaultAsync()
    {
        LeaEmailTemplate def;
        try { def = await LeaEmailTemplateStore.RestoreDefaultAsync(_session.Store, CurrentKind); }
        catch { def = LeaEmailTemplates.Default(CurrentKind); }
        _edits.Set(def);
        Show(_edits.Show(CurrentKind));
    }

    /// <summary>3.0.0 L: saves what is on screen as this organisation's default for the template. Confirms before replacing a saved
    /// default. Owner, Managers and Admins with Full Student Reporting access. Audited in the Hub.</summary>
    private async Task SetAsDefaultAsync()
    {
        if (!_session.Host.CanUseOwnerScreens()) { MessageBox.Show(this, "Only the Owner, Managers and Admins with Full Student Reporting access can set the default.", "Set as default"); return; }
        _edits.Capture(_subject.Text, _body.Html, _cc.Text);
        var t = _edits.Get(CurrentKind);
        if (!EmailAddressList.TryValidate(t.Cc, out var error)) { MessageBox.Show(this, error, "Set as default"); return; }
        try
        {
            var name = LeaEmailTemplates.TitleOf(CurrentKind);
            if (await LeaEmailTemplateStore.LoadSavedDefaultAsync(_session.Store, CurrentKind) is not null &&
                MessageBox.Show(this, "Replace the saved default for " + name + " with this subject, body and CC?", "Set as default", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;
            if (_session.Host.Audit is { } audit) await audit("Authority email default set for " + name + ". Subject: " + t.Subject);
            await LeaEmailTemplateStore.SaveDefaultAsync(_session.Store, t);
            MessageBox.Show(this, "Saved as the default for " + name + ". Restore default now uses it.", "Set as default");
        }
        catch (Exception ex) { MessageBox.Show(this, "The default was not saved. " + ex.Message, "Set as default"); }
    }

    private async void RefreshPreview()
    {
        try
        {
            var sample = EmailPreviewSample.LeaValues(CurrentKind);
            // 1.1.1: booking placeholders show their source in the preview (each real email uses that booking's answer, blank when unanswered).
            var values = new LeaEmailValues { GivenName = sample.GivenName, FamilyName = sample.FamilyName, StudentId = sample.StudentId, TeacherName = sample.TeacherName,
                Assessment = sample.Assessment, Outstanding = sample.Outstanding, Date = sample.Date, Extra = EmailPlaceholders.AuthorityBooking.ToDictionary(p => p.Token, p => "(" + p.Description + ")") };
            var subject = LeaEmailTemplates.Apply(_subject.Text, values);
            var body = LeaEmailTemplates.Apply(_body.Html, values);
            var choice = await EmailSignature.LoadChoiceAsync(_session.Store, _session.Settings, AppVersion.Current);
            var html = EmailSignature.PreviewDocument(subject, body, choice);
            if (IsHandleCreated) BeginInvoke(() => _preview.SetHtml(html));
            else _preview.SetHtml(html);
        }
        catch
        {
            try { _preview.SetHtml("<html><body>The preview could not be rendered.</body></html>"); } catch (Exception ignoredEx) { VUSR.SharePoint.Core.SrIgnored.Note("StudentReporting", "Handled and carried on (AuthorityEmailsPanel.cs line 187)", ignoredEx); }
        }
    }
}
