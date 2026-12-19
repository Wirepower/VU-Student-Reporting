using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>4.0.0 Profiling attention, teacher side (Frank, 6 Dec 2026 12:11pm): the only change on Teacher Home is the
/// " (requires profiling attention)" marker on students the last saved scan lists (red or amber). The student list, its ticks, the caption
/// and every other control are unchanged. Teachers never scan or refresh. To email them, tick the students, pick Profiling Correspondence
/// as the email subject and press Submit: each student gets their own units list from a live lookup (ProfilingCorrespondenceBulk).</summary>
public sealed partial class TeacherHomePanel
{
    private IReadOnlyList<AttentionResult> _attention = [];
    private IReadOnlyList<AttentionResult> _attentionAll = [];
    /// <summary>4.0.0 (approved 7:45pm): students whose profiling exception is in force. No marker, no EXEMPLAR PROFILING ALERT!, no Profiling
    /// Correspondence and no outstanding profiling cards wording for them until the review date passes.</summary>
    private IReadOnlySet<string> _attentionInForce = new HashSet<string>();

    private void InitProfilingAttentionMarks() => _students.ItemText = StudentItemText;

    private string StudentItemText(StudentListItem s) => ProfilingAttention.Marked(s.DisplayText, s.StudentId, _attention);

    /// <summary>Reads the saved list (no Exemplar call). A missing list or a read failure leaves the student list without markers.</summary>
    private async Task LoadProfilingAttentionMarksAsync()
    {
        try
        {
            if (_session.IsTestMode) await ProfilingAttentionSample.SeedAsync(_session.Store, _ => "");   // SAMPLE and Demo only: fictional saved list
            var store = new ProfilingAttentionStore(_session.Store);
            var (results, _, _, _) = await store.LoadAsync();
            var (shown, inForce, _) = await store.LoadForTeachersAsync(DateOnly.FromDateTime(DateTime.Now));
            _attentionAll = results;
            _attentionInForce = inForce;
            _attention = ProfilingAttention.Listed(shown);
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            LeaLog.Write("Profiling attention list could not be read: " + ex.GetType().Name);
            _attention = [];
        }
        _students.RefreshItemText();
        ApplyProfilingAlert();
    }

    private static string ExceptedLeftOutText(int n) =>
        n == 1 ? "1 student has a profiling exception, so they were left out." : $"{n} students have a profiling exception, so they were left out.";

    private bool ShownStudentExcepted => _shownStudentId is { } id && ProfilingExceptions.IsExcepted(_attentionInForce, id);

    /// <summary>Profiling Correspondence to the ticked students through the existing Submit path: same confirmation, same Email send mode.</summary>
    private async Task SubmitProfilingCorrespondenceAsync(List<StudentProfile> profiles, bool previewOnly)
    {
        // Students with a profiling exception in force are left out of teacher emails and counts.
        var excepted = profiles.Count(p => ProfilingExceptions.IsExcepted(_attentionInForce, p.StudentId));
        if (excepted > 0)
        {
            profiles = profiles.Where(p => !ProfilingExceptions.IsExcepted(_attentionInForce, p.StudentId)).ToList();
            if (profiles.Count == 0)
            {
                MessageBox.Show(this, ExceptedLeftOutText(excepted) + " No email was made.", "Notice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }
        var previous = Cursor;
        Cursor = Cursors.WaitCursor;
        IReadOnlyList<ProfilingCorrespondenceBulk.Item> items;
        try
        {
            items = await ProfilingCorrespondenceBulk.ComposeAsync(_session.Store, _session.Settings, previewOnly ? profiles.Take(1).ToList() : profiles,
                BuildInput().TeacherName ?? "",
                async p =>
                {
                    var q = await StudentReportingHost.QualificationForAsync(_session, p);
                    // SAMPLE and Demo: the fictional saved figures, never Exemplar.
                    if (_session.IsTestMode)
                        return _attentionAll.FirstOrDefault(r => r.Checked && StudentId.Normalize(r.StudentId) == StudentId.Normalize(p.StudentId)) is { } saved
                            ? (q, ProfilingAttention.Snapshot(saved), "")
                            : (q, (ProfilingSnapshot?)null, "SAMPLE: no made-up figures for this student.");
                    var (snap, detail, _) = await AuthorityToSitPrecheck.LoadProfilingAsync(_session.Store, _session.Settings, q, p, p.StudentId);
                    return (q, snap, detail);
                },
                DateTime.Today);
        }
        finally { Cursor = previous; }
        var ok = items.Where(i => i.Draft is not null).ToList();
        if (items.Any(i => i.Problem is not null))
        {
            if (ok.Count == 0) { MessageBox.Show(this, ProfilingCorrespondenceBulk.ProblemsText(items), "Notice", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
            if (MessageBox.Show(this, ProfilingCorrespondenceBulk.ProblemsText(items) + $"\n\nCreate the email for the other {ok.Count}?", "Notice", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        }
        if (previewOnly) { ShowHtmlPreview(ok[0].Draft!.HtmlBody, ok[0].Draft!.Subject); return; }

        var drafts = ok.Select(i => i.Draft!).ToList();
        var install = _session.Install;
        if (MailDispatch.ShouldConfirmBulk(install, drafts.Count)
            && MessageBox.Show(this, MailDispatch.BulkConfirmText(drafts.Count), "Notice", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            return;
        var delivered = MailDispatch.DeliverAll(_mail, drafts, install, _session.IsTestMode);
        if (delivered.Items.All(i => i.Outcome == MailDispatchOutcome.Failed))
        {
            MessageBox.Show(this, delivered.SummaryText(), "Outlook", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        ClearNoticeFields();
        TrainingHooks.Fire(TrainingHook.SrProfilingBulk);
        var done = install.SendAutomatically ? delivered.SummaryText() : (drafts.Count == 1 ? "Your Email has been Generated!" : "Your Emails have been Generated!");
        if (excepted > 0) done += "\n\n" + ExceptedLeftOutText(excepted);
        MessageBox.Show(this, done, "Notice", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }
}
