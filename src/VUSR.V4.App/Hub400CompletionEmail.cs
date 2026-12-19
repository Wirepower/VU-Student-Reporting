using System.Drawing;
using System.Net;
using System.Text;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>4.0.0 #28 and #45: sending the Apptrain "Add to completion list" email, for one student (Student Units) or many (Teacher Home).
/// To and CC come from Settings > Email (Apptrain), never typed or hard-coded. Draft or Send is the one shared setting. SAMPLE and Demo never
/// call Outlook and never write the real log. Only students whose email worked are logged.</summary>
internal static class CompletionEmailFlow
{
    public static string Html(string text) => WebUtility.HtmlEncode(text).Replace("\r\n", "<br>").Replace("\n", "<br>");

    public static string TableHtml(string opening, IReadOnlyList<IReadOnlyList<string>> rows, string closing)
    {
        var sb = new StringBuilder(Html(opening)).Append("<br><br><table style=\"border-collapse:collapse;font-family:Segoe UI,Arial;font-size:10pt\">");
        for (var i = 0; i < rows.Count; i++)
        {
            sb.Append("<tr>");
            foreach (var c in rows[i]) sb.Append(i == 0 ? "<th style=\"border:1px solid #999;padding:3px 6px;background:#eef2f7;text-align:left\">" : "<td style=\"border:1px solid #999;padding:3px 6px\">").Append(WebUtility.HtmlEncode(c)).Append(i == 0 ? "</th>" : "</td>");
            sb.Append("</tr>");
        }
        return sb.Append("</table><br>").Append(Html(closing)).ToString();
    }

    public static bool Simulated(AppSession s) => s.Host.IsSample || TrainingHooks.DemoActive;

    /// <summary>Drafts or sends each mail. Returns the student IDs whose email worked and the failures.</summary>
    public static (List<string> Ok, List<string> Failed) Deliver(IMailSender mail, IEnumerable<(CompletionMail Mail, string Html)> items, bool send, Func<bool>? cancelled = null)
    {
        var ok = new List<string>(); var failed = new List<string>();
        foreach (var (m, html) in items)
        {
            if (cancelled?.Invoke() == true) { failed.AddRange(m.StudentIds); continue; }
            var draft = new MailDraft { To = m.To, Cc = m.Cc, Subject = m.Subject, HtmlBody = html };
            try { if (send) mail.Send(draft); else mail.Display(draft); ok.AddRange(m.StudentIds); }
            catch (Exception) { failed.AddRange(m.StudentIds); }
        }
        return (ok, failed);
    }

    /// <summary>A last day of attendance picker: defaults to today, past dates allowed, never after today.</summary>
    public static DateTimePicker DatePicker(DateTime today) => new() { Format = DateTimePickerFormat.Custom, CustomFormat = "dd/MM/yyyy", MaxDate = today.Date, Value = today.Date, Width = 110 };

    /// <summary>Student Units: one student. Asks for the last day of attendance, shows the email, then drafts or sends it and logs it.</summary>
    public static async Task<CompletionSent?> SingleAsync(IWin32Window owner, AppSession session, IMailSender mail, StudentProfile p, QualificationDefinition? q)
    {
        var host = session.Host.Students();
        var why = CompletionEmail.WhyNot(p, q, letterOnly: false);
        if (why is not null) { MessageBox.Show(owner, why, "Add to completion list", MessageBoxButtons.OK, MessageBoxIcon.Information); return null; }
        var today = DateTime.Today;
        using var dlg = new Form { Text = "Add to completion list", FormBorderStyle = FormBorderStyle.FixedDialog, StartPosition = FormStartPosition.CenterParent, MinimizeBox = false, MaximizeBox = false, ClientSize = new Size(420, 150), Font = UiTheme.BodyFont };
        // 4.0.0 review 6 Dec: a long name used to run past the right edge of the dialog. The line now stops at the dialog edge with "..." (one line).
        var lbl = new Label { Text = $"Last day of attendance for {p.GivenName} {p.FamilyName}", AutoSize = false, AutoEllipsis = true, Size = new Size(396, 22), Location = new Point(12, 14) };
        var pick = DatePicker(today); pick.Location = new Point(12, 40);
        var note = new Label { Text = "Today or earlier. The email asks Apptrain to add the student to the completion list.", AutoSize = false, Size = new Size(396, 34), Location = new Point(12, 70), ForeColor = Color.FromArgb(85, 85, 85) };
        var go = new Button { Text = Simulated(session) ? "Preview only (SAMPLE)" : host.CompletionEmail.Send ? "Send email" : "Create draft", DialogResult = DialogResult.OK, Size = new Size(150, 28), Location = new Point(170, 112) };
        var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, Size = new Size(80, 28), Location = new Point(328, 112) };
        dlg.Controls.AddRange([lbl, pick, note, go, cancel]); dlg.AcceptButton = go; dlg.CancelButton = cancel;
        SrDpi.Manage(dlg);   // 4.0.0 (6 Dec 9:21am): scaled with the screen by SrDpi
        AppIcon.Apply(dlg);   // 19 Dec 2026: V4 app icon
        if (dlg.ShowDialog(owner) != DialogResult.OK) return null;
        if (CompletionEmail.DateProblem(pick.Value, today) is { } dp) { MessageBox.Show(owner, dp, "Add to completion list"); return null; }
        var addresses = await EmailDirectory.LoadAddressesAsync(session.Store);
        if (string.IsNullOrWhiteSpace(addresses.Apptrain)) { MessageBox.Show(owner, "There is no Apptrain address in Settings > Email. Ask the Owner to add it.", "Add to completion list"); return null; }
        var student = new CompletionStudent(p, q?.Code ?? p.Course, q?.Title ?? p.CourseTitle, pick.Value.Date);
        var m = CompletionEmail.ComposeSingle(host.CompletionEmail, addresses.Apptrain, addresses.ApptrainCc, student, host.TeacherName, host.TeacherEmail, today);
        if (Simulated(session)) { MessageBox.Show(owner, $"SAMPLE or Demo: no email is created and nothing is logged.\n\nTo: {m.To}\nSubject: {m.Subject}\n\n{m.Body}", "Preview only (SAMPLE)"); TrainingHooks.Fire(TrainingHook.SrCompletionEmail); return null; }
        var (ok, _) = Deliver(mail, [(m, Html(m.Body))], host.CompletionEmail.Send);
        if (ok.Count == 0) { MessageBox.Show(owner, "Outlook is not available, so no email was made and nothing was logged.", "Add to completion list"); return null; }
        var log = CompletionEmail.LogFor([student], host.TeacherName, CompletionEmail.Single, Guid.NewGuid(), host.CompletionEmail.Send, DateTimeOffset.UtcNow);
        if (session.Host.CompletionLogged is { } f) await f(log);
        return log[0];
    }
}

/// <summary>4.0.0 #45 the bulk window: choose students across block groups, then dates and the email mode.</summary>
internal sealed class BulkCompletionForm : Form
{
    readonly AppSession _session; readonly TeacherRoster _roster; readonly IMailSender _mail; readonly Func<string, QualificationDefinition?> _qual;
    readonly ComboBox _blocks = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 200 };
    readonly DataGridView _grid = new() { AllowUserToAddRows = false, AllowUserToDeleteRows = false, RowHeadersVisible = false, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, SelectionMode = DataGridViewSelectionMode.FullRowSelect, Name = "SrBulkGrid" };
    readonly Label _count = new() { AutoSize = true };
    readonly Label _delivery = new() { AutoSize = true, ForeColor = Color.FromArgb(85, 85, 85) };
    readonly RadioButton _combined = new() { Text = "One combined email to Apptrain", AutoSize = true };
    readonly RadioButton _perStudent = new() { Text = "One email per student", AutoSize = true };
    readonly CheckBox _sameDate = new() { Text = "Same date for all", AutoSize = true };
    readonly DateTimePicker _allDate;
    readonly Button _apply = new() { Text = "Apply to all", AutoSize = true };
    readonly Button _go = new() { Size = new Size(170, 30), Name = "SrBulkGo" };
    readonly Button _preview = new() { Text = "Preview email", Size = new Size(120, 30) };
    readonly Dictionary<string, (StudentProfile P, string? Why, bool Ticked, DateTime Date, bool Again)> _rows = new(StringComparer.Ordinal);
    IReadOnlyDictionary<string, CompletionSent> _sent = new Dictionary<string, CompletionSent>();
    readonly IReadOnlyList<string> _groups;
    readonly StudentsHost _host;
    readonly DateTime _today = DateTime.Today;

    public BulkCompletionForm(AppSession session, TeacherRoster roster, IMailSender mail, IReadOnlyList<string> groups, string startGroup, IEnumerable<string> ticked, Func<string, QualificationDefinition?> qualification)
    {
        _session = session; _roster = roster; _mail = mail; _qual = qualification; _groups = groups; _host = session.Host.Students();
        Text = "Add to completion list"; StartPosition = FormStartPosition.CenterParent; Size = new Size(1000, 640); Font = UiTheme.BodyFont; MinimizeBox = false; Name = "SrBulkCompletion";
        SrDpi.Manage(this);   // 4.0.0 (6 Dec 9:21am): grows with Windows scaling
        AppIcon.Apply(this);   // 19 Dec 2026: V4 app icon
        _allDate = CompletionEmailFlow.DatePicker(_today);
        var top = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(8), FlowDirection = FlowDirection.LeftToRight, WrapContents = true };
        var tickAll = new Button { Text = "Tick all who can be added", AutoSize = true }; var clear = new Button { Text = "Clear ticks", AutoSize = true };
        top.Controls.AddRange([new Label { Text = "Block group:", AutoSize = true, Margin = new Padding(0, 7, 4, 0) }, _blocks, tickAll, clear, _count]);
        if (CompletionEmailFlow.Simulated(session)) top.Controls.Add(new Label { Text = "SAMPLE: nothing is emailed or logged.", AutoSize = true, BackColor = UiTheme.TestBanner, ForeColor = UiTheme.TestBannerText, Padding = new Padding(6, 3, 6, 3), Margin = new Padding(12, 3, 0, 0) });
        var bottom = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, Padding = new Padding(8), FlowDirection = FlowDirection.LeftToRight, WrapContents = true };
        _combined.Checked = _host.CompletionEmail.DefaultCombined; _perStudent.Checked = !_combined.Checked;
        bottom.Controls.AddRange([_combined, _perStudent, _sameDate, _allDate, _apply, _delivery]);
        bottom.SetFlowBreak(_delivery, true);
        bottom.Controls.AddRange([_preview, _go]);
        _grid.Dock = DockStyle.Fill;
        Controls.Add(_grid); Controls.Add(top); Controls.Add(bottom);
        _grid.Columns.Add(new DataGridViewCheckBoxColumn { Name = "Tick", HeaderText = "", FillWeight = 20 });
        foreach (var (n, h, w) in new[] { ("Id", "Student ID", 50), ("Name", "Name", 90), ("Units", "Units ticked", 45), ("Employer", "Employer", 90), ("Contract", "Training contract", 70), ("Status", "Status", 150) })
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = n, HeaderText = h, FillWeight = w, ReadOnly = true });
        _grid.Columns.Add(new CalendarLikeColumn("Date", "Last day of attendance"));
        _grid.Columns.Add(new DataGridViewCheckBoxColumn { Name = "Again", HeaderText = "Send again", FillWeight = 30 });
        foreach (var g in groups) _blocks.Items.Add(g);
        foreach (var id in ticked) _pending.Add(StudentId.Normalize(id));
        _blocks.SelectedIndexChanged += (_, _) => Fill();
        tickAll.Click += (_, _) => { foreach (var id in CompletionEmail.TickAll(_rows.Select(r => (r.Key, r.Value.Why)), _sent)) _rows[id] = _rows[id] with { Ticked = true }; Fill(); };
        clear.Click += (_, _) => { foreach (var k in _rows.Keys.ToList()) _rows[k] = _rows[k] with { Ticked = false }; Fill(); };
        _apply.Click += (_, _) => { foreach (var k in _rows.Keys.ToList()) if (_rows[k].Ticked) _rows[k] = _rows[k] with { Date = _allDate.Value.Date }; Fill(); };
        _grid.CurrentCellDirtyStateChanged += (_, _) => { if (_grid.IsCurrentCellDirty) _grid.CommitEdit(DataGridViewDataErrorContexts.Commit); };
        _grid.CellValueChanged += (_, e) => OnCell(e.RowIndex, e.ColumnIndex);
        _combined.CheckedChanged += (_, _) => UpdateButtons();
        _preview.Click += (_, _) => Preview();
        _go.Click += async (_, _) => await GoAsync();
        Load += async (_, _) =>
        {
            _sent = CompletionEmail.Latest(session.Host.CompletionLog is { } f ? await f() : []);
            _blocks.SelectedItem = groups.Contains(startGroup) ? startGroup : groups.FirstOrDefault();
            if (_blocks.SelectedIndex < 0) Fill();
        };
    }

    readonly HashSet<string> _pending = new(StringComparer.Ordinal);
    bool _filling;

    void Fill()
    {
        _filling = true;
        var group = _blocks.SelectedItem as string ?? "";
        foreach (var s in _roster.StudentsInBlock(group))
        {
            var id = StudentId.Normalize(s.StudentId);
            if (_rows.ContainsKey(id) || _roster.GetProfile(id) is not { } p) continue;
            if (TestStudentExclusion.Excluded(id, p.BlockGroupCode)) continue;
            var why = CompletionEmail.WhyNot(p, _qual(p.Course), letterOnly: false);
            _rows[id] = (p, why, why is null && _pending.Contains(id) && !_sent.ContainsKey(id), _today, false);
        }
        _grid.Rows.Clear();
        foreach (var (id, r) in _rows.Where(x => string.Equals(x.Value.P.BlockGroupCode, group, StringComparison.OrdinalIgnoreCase) || x.Value.Ticked))
        {
            var sent = _sent.TryGetValue(id, out var sl) ? sl.Line : null;
            var contract = r.P.EpsilonStartDate is null && r.P.EpsilonEndDate is null ? "! Not on file" : $"{EmployerContract.D(r.P.EpsilonStartDate)} to {EmployerContract.D(r.P.EpsilonEndDate)}";
            var i = _grid.Rows.Add(r.Ticked, id, $"{r.P.GivenName} {r.P.FamilyName}", CompletionEmail.Ticked(r.P, _qual(r.P.Course)), r.P.EmployerName == "" ? "! Not on file" : r.P.EmployerName, contract, r.Why ?? sent ?? "Can be added", r.Date.ToString("dd/MM/yyyy"), r.Again);
            var row = _grid.Rows[i];
            var locked = r.Why is not null || (sent is not null && !r.Again);
            row.Cells["Tick"].ReadOnly = locked;
            row.Cells["Again"].ReadOnly = sent is null;
            if (r.Why is not null) row.DefaultCellStyle.ForeColor = Color.Gray;
            else if (CompletionEmail.Ticked(r.P, _qual(r.P.Course)) == "All units") row.Cells["Units"].Style.ForeColor = UiTheme.Ready;
        }
        _filling = false;
        UpdateButtons();
    }

    void OnCell(int row, int col)
    {
        if (_filling || row < 0) return;
        var id = _grid.Rows[row].Cells["Id"].Value as string ?? ""; if (!_rows.TryGetValue(id, out var r)) return;
        var name = _grid.Columns[col].Name;
        if (name == "Tick") r = r with { Ticked = _grid.Rows[row].Cells["Tick"].Value is true };
        else if (name == "Again") r = r with { Again = _grid.Rows[row].Cells["Again"].Value is true, Ticked = _grid.Rows[row].Cells["Again"].Value is true && r.Ticked };
        else if (name == "Date")
        {
            var text = _grid.Rows[row].Cells["Date"].Value as string ?? "";
            if (!DateTime.TryParseExact(text, ["d/M/yyyy", "dd/MM/yyyy"], System.Globalization.CultureInfo.GetCultureInfo("en-AU"), System.Globalization.DateTimeStyles.None, out var dt) || CompletionEmail.DateProblem(dt, _today) is { } p)
            { MessageBox.Show(this, "The last day of attendance must be a date, today or earlier. The old date is kept.", Text); }
            else r = r with { Date = dt.Date };
        }
        _rows[id] = r;
        BeginInvoke(Fill);
    }

    List<CompletionStudent> Ticked() => _rows.Values.Where(r => r.Ticked && r.Why is null).Select(r => new CompletionStudent(r.P, _qual(r.P.Course)?.Code ?? r.P.Course, _qual(r.P.Course)?.Title ?? r.P.CourseTitle, r.Date)).ToList();

    int Emails(int n) => n == 0 ? 0 : _combined.Checked ? (int)Math.Ceiling(n / (double)Math.Max(1, _host.CompletionEmail.CombinedLimit)) : n;

    void UpdateButtons()
    {
        var n = Ticked().Count;
        _count.Text = $"{n} ticked";
        _delivery.Text = $"Delivery: {(_host.CompletionEmail.Send ? "Send" : "Create drafts")} (set by the Owner and Managers). To and CC come from Settings > Email (Apptrain).";
        _go.Text = CompletionEmail.ButtonText(_host.CompletionEmail, Emails(n), CompletionEmailFlow.Simulated(_session));
        _go.Enabled = _preview.Enabled = n > 0;
    }

    async Task<(string To, string Cc)?> AddressesAsync()
    {
        var a = await EmailDirectory.LoadAddressesAsync(_session.Store);
        if (string.IsNullOrWhiteSpace(a.Apptrain)) { MessageBox.Show(this, "There is no Apptrain address in Settings > Email. Ask the Owner to add it.", Text); return null; }
        return (a.Apptrain, a.ApptrainCc);
    }

    List<(CompletionMail Mail, string Html)> Compose(List<CompletionStudent> s, string to, string cc)
    {
        var o = _host.CompletionEmail;
        if (!_combined.Checked) return s.Select(x => { var m = CompletionEmail.ComposeSingle(o, to, cc, x, _host.TeacherName, _host.TeacherEmail, _today); return (m, CompletionEmailFlow.Html(m.Body)); }).ToList();
        var parts = s.Chunk(Math.Max(1, o.CombinedLimit)).ToList();
        var mails = CompletionEmail.ComposeCombined(o, to, cc, s, _host.TeacherName, _host.TeacherEmail, _today);
        string Fill(string t, CompletionStudent[] part) => t.Replace("{StudentCount}", part.Length.ToString()).Replace("{BlockGroups}", string.Join(", ", part.Select(x => x.Profile.BlockGroupCode).Distinct()))
            .Replace("{TeacherName}", _host.TeacherName).Replace("{TeacherEmail}", _host.TeacherEmail).Replace("{Today}", _today.ToString("dd/MM/yyyy"));
        return mails.Select((m, i) => (m, CompletionEmailFlow.TableHtml(Fill(o.CombinedOpening, parts[i]), CompletionEmail.Table(o, parts[i], _host.TeacherName, _host.TeacherEmail, _today), Fill(o.CombinedClosing, parts[i])))).ToList();
    }

    async void Preview()
    {
        if (await AddressesAsync() is not { } a) return;
        var mails = Compose(Ticked(), a.To, a.Cc);
        if (mails.Count == 0) return;
        var m = mails[0].Mail;
        MessageBox.Show(this, $"To: {m.To}\nCc: {m.Cc}\nSubject: {m.Subject}\n\n{m.Body}", mails.Count > 1 ? $"Email 1 of {mails.Count}" : "Preview email");
    }

    async Task GoAsync()
    {
        var students = Ticked();
        var (refuse, confirm) = CompletionEmail.BulkCheck(students.Count, _combined.Checked, _host.CompletionEmail);
        if (refuse is not null) { MessageBox.Show(this, refuse, Text); return; }
        if (confirm && MessageBox.Show(this, $"This makes {students.Count} separate emails. One combined email may be easier for Apptrain. Make {students.Count} emails anyway?", "Are you sure?", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        var now = CompletionEmail.Latest(_session.Host.CompletionLog is { } f ? await f() : []);
        var meanwhile = CompletionEmail.SentMeanwhile(students.Select(s => s.Profile.StudentId), _sent, now);
        if (meanwhile.Count > 0 && MessageBox.Show(this, $"Someone sent the completion email for {string.Join(", ", meanwhile)} since this window opened. Include them again?", Text, MessageBoxButtons.YesNo) != DialogResult.Yes)
            students = students.Where(s => !meanwhile.Contains(StudentId.Normalize(s.Profile.StudentId))).ToList();
        // a student who stopped qualifying is dropped with a message
        await _roster.ReloadAsync();
        var dropped = students.Where(s => CompletionEmail.WhyNot(_roster.GetProfile(s.Profile.StudentId), _qual(s.Profile.Course), false) is not null).ToList();
        if (dropped.Count > 0) { MessageBox.Show(this, $"No longer qualifying, left out: {string.Join(", ", dropped.Select(d => d.Profile.StudentId))}.", Text); students = students.Except(dropped).ToList(); }
        if (students.Count == 0) return;
        if (await AddressesAsync() is not { } a) return;
        var mails = Compose(students, a.To, a.Cc);
        if (CompletionEmailFlow.Simulated(_session))
        {
            MessageBox.Show(this, $"SAMPLE or Demo: {mails.Count} email{(mails.Count == 1 ? "" : "s")} would be made. Nothing is emailed or logged.\n\n{mails[0].Mail.Subject}\n\n{mails[0].Mail.Body}", "Preview only (SAMPLE)");
            TrainingHooks.Fire(TrainingHook.SrCompletionEmail);
            return;
        }
        _go.Enabled = false;
        var (ok, failed) = CompletionEmailFlow.Deliver(_mail, mails, _host.CompletionEmail.Send);
        var log = CompletionEmail.LogFor(students.Where(s => ok.Contains(s.Profile.StudentId)), _host.TeacherName, _combined.Checked ? CompletionEmail.Combined : CompletionEmail.PerStudent, Guid.NewGuid(), _host.CompletionEmail.Send, DateTimeOffset.UtcNow);
        if (log.Count > 0 && _session.Host.CompletionLogged is { } logged && !await logged(log)) MessageBox.Show(this, "The emails were made but the log could not be saved. Check the history before sending again.", Text);
        _sent = CompletionEmail.Latest(_session.Host.CompletionLog is { } f2 ? await f2() : log);
        foreach (var k in _rows.Keys.ToList()) _rows[k] = _rows[k] with { Ticked = failed.Contains(k), Again = false };
        Fill();
        MessageBox.Show(this, failed.Count == 0 ? $"Done. {ok.Count} student{(ok.Count == 1 ? "" : "s")} logged." : $"{ok.Count} done. These did not work and are still ticked, so you can try again: {string.Join(", ", failed)}.{(ok.Count == 0 ? " Outlook may not be available." : "")}", Text);
    }

    /// <summary>A plain text column for dd/mm/yyyy dates (checked on edit, never after today).</summary>
    sealed class CalendarLikeColumn : DataGridViewTextBoxColumn
    {
        public CalendarLikeColumn(string name, string header) { Name = name; HeaderText = header; FillWeight = 60; }
    }
}
