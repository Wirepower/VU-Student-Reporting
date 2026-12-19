using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>Inline general Email Templates editor. Authority to Sit templates are not listed here.</summary>
internal sealed class EmailTemplatesPanel : UserControl
{
    private readonly AppSession _session;
    private readonly ComboBox _subjects = new() { DropDownStyle = ComboBoxStyle.DropDown, Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top };
    private readonly TextBox _subjectBox = new() { BorderStyle = BorderStyle.FixedSingle, Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top, Dock = DockStyle.Fill };
    private readonly TextBox _ccBox = new() { BorderStyle = BorderStyle.FixedSingle, Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top, Dock = DockStyle.Fill };
    private readonly TextBox _helpBox = new()
    {
        Height = 56,
        Multiline = true,
        ScrollBars = ScrollBars.Vertical,
        BorderStyle = BorderStyle.FixedSingle,
        Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top,
        Dock = DockStyle.Fill
    };
    private readonly HtmlBodyEditor _bodyBox = new();
    private readonly HtmlPreviewControl _preview = new();
    private readonly PlaceholderHelpList _placeholders = new(EmailPlaceholders.Notice);
    private readonly PlaceholderHelpList _profilingPlaceholders = new(ProfilingCorrespondence.Placeholders) { Visible = false };
    private bool IsProfiling => string.Equals(_subjects.Text.Trim(), ProfilingCorrespondence.TemplateTitle, StringComparison.OrdinalIgnoreCase);

    public EmailTemplatesPanel(AppSession session)
    {
        _session = session;
        Dock = DockStyle.Fill;
        BackColor = Color.White;
        Padding = new Padding(12);

        var hint = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(720, 0),
            Padding = new Padding(0, 0, 0, 6),
            Dock = DockStyle.Top,
            Text = "Edit the subject, optional CC, HTML body and help text for general notice emails. " +
                   "Authority to Sit emails are edited on the Authority Emails tab and are not listed here. " +
                   "Choose Profiling Correspondence to edit the profiling email. Its unit list is set on the Profiling Units tab and is the same list as the Exemplar Profiling Outstanding Alert. " +
                   "Write the email as it will be seen. Placeholders appear as [tags]; click one on the right to insert it at the cursor. Preview fills a sample student and the global email signature."
        };

        _subjects.SelectedIndexChanged += async (_, _) => await LoadSelected();
        _subjectBox.TextChanged += (_, _) => RefreshPreview();
        _bodyBox.HtmlChanged += (_, _) => RefreshPreview();
        _placeholders.InsertRequested += (_, item) => _bodyBox.Insert(item);
        _profilingPlaceholders.InsertRequested += (_, item) => _bodyBox.Insert(item);

        var add = UiTheme.SecondaryButton("Add / Save");
        add.Click += async (_, _) => await SaveAsync();
        var delete = UiTheme.SecondaryButton("Delete");
        delete.Click += async (_, _) => await DeleteAsync();
        var restore = UiTheme.SecondaryButton("Restore default");
        restore.Width = 150;
        restore.Click += async (_, _) => await RestoreAsync();
        var buttons = SettingsLayout.ButtonRow(add, delete, restore);

        var grid = SettingsLayout.AlignedGrid(
            ("Choose subject", _subjects),
            ("Subject", _subjectBox),
            ("CC (optional)", _ccBox),
            ("Help text", _helpBox));
        grid.Dock = DockStyle.Top;
        grid.Height = 200;
        grid.AutoSize = false;

        var split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Orientation = Orientation.Horizontal,
            SplitterDistance = 180,
            Panel1MinSize = 80,
            Panel2MinSize = 80
        };
        var bodyHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(0, 4, 0, 0) };
        var placeholderHost = new Panel { Dock = DockStyle.Right, Width = 240, Padding = new Padding(8, 22, 0, 0) };
        placeholderHost.Controls.Add(_placeholders);
        placeholderHost.Controls.Add(_profilingPlaceholders);
        bodyHost.Controls.Add(_bodyBox);
        bodyHost.Controls.Add(placeholderHost);
        bodyHost.Controls.Add(new Label { Text = "Email body", Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(0, 0, 0, 2) });
        var previewHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(0, 4, 0, 0) };
        previewHost.Controls.Add(_preview);
        previewHost.Controls.Add(new Label { Text = "Preview (sample student)", Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(0, 0, 0, 2) });
        split.Panel1.Controls.Add(bodyHost);
        split.Panel2.Controls.Add(previewHost);

        Controls.Add(split);
        Controls.Add(buttons);
        Controls.Add(grid);
        Controls.Add(hint);
        _ = Reload();
    }

    public void RefreshSignaturePreview() => RefreshPreview();

    private async Task Reload(string? select = null)
    {
        var list = await EmailDirectory.LoadSubjectsAsync(_session.Store);
        _subjects.Items.Clear();
        _subjects.Items.Add(ProfilingCorrespondence.TemplateTitle);
        foreach (var s in list)
        {
            if (LeaEmailTemplates.IsAuthoritySubject(s)) continue;
            _subjects.Items.Add(s);
        }
        if (select is not null && _subjects.Items.Contains(select))
            _subjects.SelectedItem = select;
        else if (_subjects.Items.Count > 0 && _subjects.SelectedIndex < 0)
            _subjects.SelectedIndex = _subjects.Items.Count > 1 ? 1 : 0;
        await LoadSelected();
    }

    private async Task LoadSelected()
    {
        var subject = _subjects.Text.Trim();
        _subjectBox.Text = subject;
        var profiling = IsProfiling;
        _placeholders.Visible = !profiling;
        _profilingPlaceholders.Visible = profiling;
        _helpBox.Enabled = !profiling;
        _ccBox.Enabled = !profiling;
        if (profiling)
        {
            var t = await ProfilingCorrespondenceStore.LoadTemplateAsync(_session.Store);
            _subjectBox.Text = t.Subject;
            _helpBox.Text = "";
            _ccBox.Text = "";
            _bodyBox.Html = t.HtmlBody;
            RefreshPreview();
            return;
        }
        if (subject.Length == 0)
        {
            _helpBox.Text = "";
            _bodyBox.Html = "";
            _ccBox.Text = "";
            RefreshPreview();
            return;
        }
        _helpBox.Text = await EmailDirectory.LoadTemplateHelpAsync(_session.Store, subject) ?? "";
        _bodyBox.Html = await EmailDirectory.LoadTemplateBodyAsync(_session.Store, subject) ?? "";
        try { _ccBox.Text = await EmailDirectory.LoadTemplateCcAsync(_session.Store, subject); }
        catch { _ccBox.Text = ""; }
        RefreshPreview();
    }

    private async void RefreshPreview()
    {
        try
        {
            var subject = _subjectBox.Text.Trim();
            if (IsProfiling)
            {
                var sample = EmailPreviewSample.Student;
                var units = ProfilingCorrespondence.FilterUnits(
                    new[]
                    {
                        new ProfilingUnitResult("UEECD0007", "Apply work health and safety regulations, codes and practices in the workplace", 40, 50),
                        new ProfilingUnitResult("UEEEL0021", "Provide solutions to basic electrical engineering problems", 80, null)
                    },
                    ProfilingCorrespondence.DefaultUnitSettings());
                var pDate = new DateTime(DateTime.Today.Year, 1, 15); // preview date (fictional)
                var pSubject = ProfilingCorrespondence.BuildSubject(subject, sample.GivenName, sample.FamilyName, sample.StudentId, "Test Teacher", pDate);
                var pBody = ProfilingCorrespondence.BuildBodyHtml(_bodyBox.Html, sample.GivenName, sample.FamilyName, sample.StudentId, "Test Teacher", pDate, units);
                var pChoice = await EmailSignature.LoadChoiceAsync(_session.Store, _session.Settings, AppVersion.Current);
                if (IsHandleCreated)
                    BeginInvoke(() => _preview.SetHtml(EmailSignature.PreviewDocument(pSubject, pBody, pChoice)));
                else
                    _preview.SetHtml(EmailSignature.PreviewDocument(pSubject, pBody, pChoice));
                return;
            }
            var input = EmailPreviewSample.Notice(subject, AppVersion.Current);
            var filled = EmailTemplateEngine.Fill(_bodyBox.Html ?? "", EmailPreviewSample.Student, input, new DateTime(DateTime.Today.Year, 1, 15));
            var choice = await EmailSignature.LoadChoiceAsync(_session.Store, _session.Settings, AppVersion.Current);
            if (IsHandleCreated)
                BeginInvoke(() => _preview.SetHtml(EmailSignature.PreviewDocument(subject, filled, choice)));
            else
                _preview.SetHtml(EmailSignature.PreviewDocument(subject, filled, choice));
        }
        catch
        {
            try { _preview.SetHtml("<html><body>The preview could not be rendered.</body></html>"); } catch (Exception ignoredEx) { VUSR.SharePoint.Core.SrIgnored.Note("StudentReporting", "Handled and carried on (EmailTemplatesPanel.cs line 188)", ignoredEx); }
        }
    }

    private async Task SaveAsync()
    {
        var subject = _subjectBox.Text.Trim();
        if (IsProfiling)
        {
            if (subject.Length == 0)
            {
                MessageBox.Show(this, "A subject is required.", "Email Templates", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            await ProfilingCorrespondenceStore.SaveTemplateAsync(_session.Store, new ProfilingEmailTemplate { Subject = subject, HtmlBody = _bodyBox.Html });
            MessageBox.Show(this, "The Profiling Correspondence template was saved.", "Email Templates", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (subject.Length == 0)
        {
            MessageBox.Show(this, "A subject is required.", "Email Templates", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (LeaEmailTemplates.IsAuthorityEmailsItem(subject, subject))
        {
            MessageBox.Show(this,
                "Authority to Sit emails are edited on the Authority Emails tab, not here.",
                "Email Templates", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (!EmailAddressList.TryValidate(_ccBox.Text, out var error))
        {
            MessageBox.Show(this, error, "Email Templates", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        await UpsertTemplate(_session.Store, subject, _bodyBox.Html, _helpBox.Text, _ccBox.Text);
        await Reload(subject);
        MessageBox.Show(this, "The template was saved.", "Email Templates", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private async Task DeleteAsync()
    {
        var subject = _subjectBox.Text.Trim();
        if (IsProfiling)
        {
            MessageBox.Show(this, "The Profiling Correspondence template cannot be deleted. Use Restore default to reset it.", "Email Templates", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (subject.Length == 0) return;
        if (LeaEmailTemplates.IsAuthorityEmailsItem(subject, subject))
        {
            MessageBox.Show(this, "Authority to Sit emails cannot be deleted from this list.", "Email Templates", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (MessageBox.Show(this, "Delete the template for '" + subject + "'?", "Delete template", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            return;
        var items = await _session.Store.GetItemsAsync(SharePointSchema.EmailTemplates);
        var ids = items
            .Where(r => !LeaEmailTemplates.IsAuthorityEmailsItem(Text(r, "Title"), Text(r, "EmailSubject")) &&
                        string.Equals(Text(r, "EmailSubject"), subject, StringComparison.OrdinalIgnoreCase))
            .Select(r => r.TryGetValue("ID", out var id) ? id : null)
            .Where(id => id is not null)
            .Cast<object>()
            .ToList();
        if (ids.Count > 0)
            await _session.Store.DeleteItemsAsync(SharePointSchema.EmailTemplates, ids);
        await Reload();
    }

    private async Task RestoreAsync()
    {
        var subject = _subjects.Text.Trim();
        if (subject.Length == 0) return;
        if (IsProfiling)
        {
            if (MessageBox.Show(this, "Restore the built-in subject and body for the Profiling Correspondence email? Your edits to this template will be replaced.",
                    "Restore default", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;
            _subjectBox.Text = ProfilingCorrespondence.DefaultSubject;
            _bodyBox.Html = ProfilingCorrespondence.DefaultBodyHtml;
            await ProfilingCorrespondenceStore.SaveTemplateAsync(_session.Store, ProfilingCorrespondence.DefaultTemplate());
            RefreshPreview();
            return;
        }
        if (BuiltInDefaults.FindTemplate(subject) is null)
        {
            MessageBox.Show(this, "There is no built-in default for '" + subject + "'.", "Restore default", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (MessageBox.Show(
                this,
                "Restore the built-in default subject, body and help for '" + subject + "'? Your edits to this template will be replaced. The CC field is kept.",
                "Restore default",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question) != DialogResult.Yes)
            return;
        if (!await BuiltInDefaults.RestoreTemplateAsync(_session.Store, subject))
        {
            MessageBox.Show(this, "There is no built-in default for '" + subject + "'.", "Restore default", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        var restored = BuiltInDefaults.FindTemplate(subject)!;
        await Reload(restored.Subject);
        _subjectBox.Text = restored.Subject;
        _bodyBox.Html = restored.Body;
        _helpBox.Text = restored.Help;
        MessageBox.Show(this, "The built-in default was restored.", "Restore default", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    public static async Task UpsertTemplate(ISiteStore store, string subject, string body, string help, string cc)
    {
        var items = await store.GetItemsAsync(SharePointSchema.EmailTemplates);
        var row = items.FirstOrDefault(r =>
            !LeaEmailTemplates.IsAuthorityEmailsItem(Text(r, "Title"), Text(r, "EmailSubject")) &&
            string.Equals(Text(r, "EmailSubject"), subject, StringComparison.OrdinalIgnoreCase));
        var fields = new Dictionary<string, object?>
        {
            ["Title"] = subject,
            ["EmailSubject"] = subject,
            ["EmailBody"] = body,
            ["EmailHelp"] = help,
            ["EmailCc"] = EmailAddressList.Normalize(cc)
        };
        try
        {
            if (row is not null && row.TryGetValue("ID", out var id) && id is not null)
                await store.UpdateItemFieldsAsync(SharePointSchema.EmailTemplates, id, fields);
            else
                await store.AddItemsAsync(SharePointSchema.EmailTemplates, new[] { fields });
        }
        catch
        {
            fields.Remove("EmailCc");
            if (row is not null && row.TryGetValue("ID", out var id2) && id2 is not null)
                await store.UpdateItemFieldsAsync(SharePointSchema.EmailTemplates, id2, fields);
            else
                await store.AddItemsAsync(SharePointSchema.EmailTemplates, new[] { fields });
        }
    }

    private static string Text(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) && value is not null ? value.ToString()?.Trim() ?? "" : "";
}
