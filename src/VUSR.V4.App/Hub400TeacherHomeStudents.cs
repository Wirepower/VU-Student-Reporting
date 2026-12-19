using System.Drawing;
using System.Net;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>4.0.0 #27 #45: the Employer and training contract panel, the Add to completion list... button and the Students by employer list.</summary>
public sealed partial class TeacherHomePanel
{
    private EmployerContractPanel _employerPanel = null!;
    private int _employerShift;
    private int _studentsFullWidth;
    /// <summary>The row for EXEMPLAR PROFILING ALERT! above the employer panel (15.75 pt bold is about 28 px tall). 14 Dec 2026 (Frank): Amend/Assign Exemplar profiling email sits at its far left and Check Students Units at its far right.</summary>
    internal const int AlertRowHeight = 30;
    private readonly Button _bulkCompletion = new() { Text = "Add to completion list...", Name = "SrBulkCompletion", Visible = false, Font = new Font("Segoe UI", 9F) };
    private readonly Button _byEmployer = new() { Text = "Students by employer", Name = "SrStudentsByEmployer", Visible = false, Font = new Font("Segoe UI", 8.25F) };

    /// <summary>Runs after ApplyHubLook and before InitResitBanner so the resit rows move with everything else.</summary>
    private void InitEmployerPanel()
    {
        var top = _selectedGroup.Bottom + 4;
        // 4.0.0 (Frank Offer, mockup sr-main-logo-label.png approved 29 Nov 2026): EXEMPLAR PROFILING ALERT! has its own row (AlertRowHeight)
        // between the yellow Selected Student box and the employer panel, so it never touches the panel border, title or days remaining badge.
        _employerShift = EmployerContractPanel.PanelHeight + 8 + AlertRowHeight;
        foreach (Control c in Controls) if (c.Top >= top) c.Top += _employerShift;
        // 14 Dec 2026 (Mockup A): the alert row and the employer panel are in the left column (the yellow box runs full width above them)
        // 14 Dec 2026 (Frank): Amend/Assign Exemplar profiling email at the far left and Check Students Units at the far right of this row, the red alert
        // text centred between them (ArrangeAlertRow keeps it so at every width and scale)
        _amendExemplar.Location = new Point(LeftColumnLeft, top);
        _checkUnits.Location = new Point(LeftColumnLeft + LeftColumnWidth - _checkUnits.Width, top);
        var alertRoom = Math.Max(_amendExemplar.Width, _checkUnits.Width) + AlertRowGap;
        _profilingAlert.SetBounds(LeftColumnLeft + alertRoom, top, LeftColumnWidth - 2 * alertRoom, AlertRowHeight);
        _investigationBanner.Location = new Point(LeftColumnLeft + 2, top);
        _employerPanel = new EmployerContractPanel(LeftColumnWidth) { Location = new Point(LeftColumnLeft, top + AlertRowHeight) };
        Controls.Add(_employerPanel);
        foreach (Control c in new Control[] { _notEmployed, _incorrectEmployment, _unemployedSince }) _employerPanel.Adopt(c);
        Height += _employerShift;
        MinimumSize = new Size(MinimumSize.Width, MinimumSize.Height + _employerShift);
        // 14 Dec 2026 (Mockup A): the right column, from the alert row down to the bottom of the Submit button, beside the left column.
        _summary.Bounds = new Rectangle(SummaryLeft, top, FormWidth - PageMargin - SummaryLeft, Height - PageMargin - top);
        Controls.Add(_summary);
        // 14 Dec 2026 (Mockup A): Students by employer and Add to completion list... sit in the student row after the list, which gives them its room.
        _studentsFullWidth = _students.Width;
        Standard(_bulkCompletion);
        Controls.Add(_bulkCompletion);
        Standard(_byEmployer);
        Controls.Add(_byEmployer);
        PlaceStudentButtons(false, false);
        _employerPanel.EmailEmployer.Click += (_, _) => EmailEmployer();
        _bulkCompletion.Click += async (_, _) => await OpenBulkCompletionAsync();
        _byEmployer.Click += (_, _) => { using var f = new StudentsByEmployerForm(_roster); f.ShowDialog(this); };
    }

    private StudentsHost StudentsSettings()
    {
        try { return _session.Host.Students(); } catch { return new StudentsHost(); }
    }

    private void ShowEmployerPanel(StudentProfile? profile)
    {
        if (profile is null) { _employerPanel.Visible = false; return; }
        _employerPanel.Show(profile, DateTime.Today, StudentsSettings().EndingSoonDays, null, ProfilingExceptions.IsExcepted(_attentionInForce, profile.StudentId));
        TrainingHooks.Fire(TrainingHook.SrEmployerPanel);
    }

    private void UpdateStudentsButtons()
    {
        var host = StudentsSettings();
        var bulk = host.CanSendCompletion && _blocks.Items.Count > 0;
        var employer = host.SeesEmployerList && _blocks.Items.Count > 0;
        _bulkCompletion.Visible = bulk;
        var n = _pick.CheckedIds.Count;
        _bulkCompletion.Text = n > 0 ? $"Add to completion list... ({n})" : "Add to completion list...";
        _byEmployer.Visible = employer;
        // 4.0.0 review 6 Dec: a hidden button leaves no gap; the student list takes its space again.
        PlaceStudentButtons(employer, bulk);
        if (!_arrangingFit) ArrangeFullWidth();   // 14 Dec 2026: the student row changed, fit it to the window again
    }

    /// <summary>14 Dec 2026 (Mockup A): the student list, then Students by employer, then Add to completion list... in one row (at the page's scale).</summary>
    private void PlaceStudentButtons(bool employer, bool bulk)
    {
        var k = LayoutScale;
        var row = SrDpiLayout.StudentsRow(StudentsLeft, _studentsFullWidth, employer, bulk);
        int S(int v) => (int)Math.Round(v * k, MidpointRounding.AwayFromZero);
        _students.Width = S(StudentsLeft + row.ListWidth) - S(StudentsLeft);
        _byEmployer.Bounds = new Rectangle(S(row.EmployerLeft), _students.Top, S(row.EmployerLeft + SrDpiLayout.EmployerButtonWidth) - S(row.EmployerLeft), _students.Height);
        _bulkCompletion.Bounds = new Rectangle(S(row.CompletionLeft), _students.Top, S(row.CompletionLeft + SrDpiLayout.CompletionButtonWidth) - S(row.CompletionLeft), _students.Height);
    }

    internal const int StudentsLeft = 175;

    private void EmailEmployer()
    {
        if (_employerPanel.Profile is not { } p || string.IsNullOrWhiteSpace(p.EmployerEmail)) return;
        var contact = EmployerContract.ContactName(p);
        var host = StudentsSettings();
        var body = $"Dear {(contact.Length > 0 ? contact : p.EmployerName)},<br><br>I am writing about your apprentice {WebUtility.HtmlEncode(p.GivenName + " " + p.FamilyName)} (Student ID {WebUtility.HtmlEncode(p.StudentId)}).<br><br><br>Kind regards,<br>{WebUtility.HtmlEncode(host.TeacherName)}";
        var draft = new MailDraft { To = p.EmployerEmail, Subject = $"{p.GivenName} {p.FamilyName} – apprenticeship", HtmlBody = body, PreserveOutlookDefaultSignature = true };
        if (CompletionEmailFlow.Simulated(_session)) { MessageBox.Show(this, $"SAMPLE or Demo: no email is created.\n\nTo: {draft.To}\nSubject: {draft.Subject}", "Email this employer"); return; }
        try
        {
            // the existing draft-or-send setting
            if (_session.Install.SendAutomatically) _mail.Send(draft); else _mail.Display(draft);
        }
        catch (Exception ex) { LeaLog.Write("Email this employer failed. " + ex.GetType().Name); MessageBox.Show(this, "Outlook is not available, so the email was not made.", "Email this employer"); }
    }

    private async Task OpenBulkCompletionAsync()
    {
        IReadOnlyList<QualificationDefinition> all;
        try { all = await QualificationStore.LoadAllAsync(_session.Store); }
        catch (Exception ex) when (ex is not OperationCanceledException) { LeaLog.Write("Qualifications failed to load; using UEE30820 rules. " + ex.GetType().Name); all = [Qualifications.Uee30820]; }
        QualificationDefinition? Q(string code) => Qualifications.NormalizeCode(code).Length == 0 ? null : Qualifications.Resolve(code, all).Qualification;
        var groups = _blocks.Items.Cast<object>().Select(o => o.ToString() ?? "").Where(g => g.Length > 0 && !TestStudentExclusion.Excluded(null, g)).ToList();
        using var f = new BulkCompletionForm(_session, _roster, _mail, groups, _blocks.SelectedItem?.ToString() ?? "", _pick.CheckedIds, Q);
        f.ShowDialog(this);
    }
}

/// <summary>4.0.0 #27: Owner, Managers and Admins see the students with an Employer column, an employer filter and Group by employer.</summary>
internal sealed class StudentsByEmployerForm : Form
{
    readonly TeacherRoster _roster;
    readonly ComboBox _employer = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 300 };
    readonly CheckBox _group = new() { Text = "Group by employer", AutoSize = true };
    readonly DataGridView _grid = new() { Dock = DockStyle.Fill, ReadOnly = true, AllowUserToAddRows = false, RowHeadersVisible = false, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, Name = "SrByEmployerGrid" };
    public const string AllEmployers = "All employers";

    public StudentsByEmployerForm(TeacherRoster roster)
    {
        _roster = roster;
        Text = "Students by employer"; Size = new Size(1000, 600); StartPosition = FormStartPosition.CenterParent; Font = UiTheme.BodyFont;
        SrDpi.Manage(this);   // 4.0.0 (6 Dec 9:21am): grows with Windows scaling
        AppIcon.Apply(this);   // 19 Dec 2026: V4 app icon
        var top = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(8) };
        top.Controls.AddRange([new Label { Text = "Employer:", AutoSize = true, Margin = new Padding(0, 6, 4, 0) }, _employer, _group]);
        Controls.Add(_grid); Controls.Add(top);
        foreach (var h in new[] { "Employer", "Student ID", "Name", "Block group", "Course", "Status", "Contract start", "Contract end" }) _grid.Columns.Add(h.Replace(" ", ""), h);
        var rows = Rows();
        _employer.Items.Add(AllEmployers);
        foreach (var e in rows.Select(r => Name(r)).Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(e => e, StringComparer.OrdinalIgnoreCase)) _employer.Items.Add(e);
        _employer.SelectedIndex = 0;
        _employer.SelectedIndexChanged += (_, _) => Fill();
        _group.CheckedChanged += (_, _) => Fill();
        Fill();
    }

    static string Name(AgreementRow r) => string.IsNullOrWhiteSpace(r.EmployerName) ? "Not on file" : r.EmployerName.Trim();

    IReadOnlyList<AgreementRow> Rows() => _roster.AgreementRows().Where(r => !TestStudentExclusion.Excluded(r.StudentId, r.BlockGroupCode)).ToList();

    void Fill()
    {
        _grid.Rows.Clear();
        var pick = _employer.SelectedItem as string ?? AllEmployers;
        var rows = Rows().Where(r => pick == AllEmployers || string.Equals(Name(r), pick, StringComparison.OrdinalIgnoreCase));
        rows = _group.Checked ? rows.OrderBy(Name, StringComparer.OrdinalIgnoreCase).ThenBy(r => r.FamilyName) : rows.OrderBy(r => r.FamilyName).ThenBy(r => r.GivenName);
        string? last = null;
        foreach (var r in rows)
        {
            if (_group.Checked && !string.Equals(last, Name(r), StringComparison.OrdinalIgnoreCase))
            {
                last = Name(r);
                var h = _grid.Rows.Add(last, "", "", "", "", "", "", "");
                _grid.Rows[h].DefaultCellStyle.Font = new Font(_grid.Font, FontStyle.Bold);   // 4.0.0: the grid's scaled size
                _grid.Rows[h].DefaultCellStyle.BackColor = Color.FromArgb(238, 242, 247);
            }
            _grid.Rows.Add(_group.Checked ? "" : Name(r), r.StudentId, $"{r.GivenName} {r.FamilyName}", r.BlockGroupCode, r.Course, r.AgreementStatus, EmployerContract.D(r.EpsilonStartDate), EmployerContract.D(r.EpsilonEndDate));
        }
    }
}
