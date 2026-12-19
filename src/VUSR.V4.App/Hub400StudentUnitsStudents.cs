using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>4.0.0 #27 and #28: the Employer and training contract panel and the Apptrain "Add to completion list" button on Student Units.</summary>
internal sealed partial class StudentUnitsForm
{
    private EmployerContractPanel _employerPanel = null!;
    private readonly Button _completion = new() { Text = CompletionButtonText, Name = "SrAddToCompletionList", Visible = false, Font = new Font("Segoe UI", 9F) };
    private readonly Label _completionSent = new() { AutoSize = false, Name = "SrCompletionSent", ForeColor = Color.FromArgb(25, 120, 60), TextAlign = ContentAlignment.MiddleLeft, Visible = false };
    public const string CompletionButtonText = "Email Apptrain: add to completion list";

    private void InitEmployerPanel()
    {
        var top = _selectedGroup.Bottom + 3;
        var shift = EmployerContractPanel.PanelHeight - 22 + 6;   // no employment ticks here, so the tick row is not used
        foreach (Control c in Controls) if (c.Top >= top) c.Top += shift;
        _employerPanel = new EmployerContractPanel(_selectedGroup.Width) { Location = new Point(_selectedGroup.Left, top) };
        _employerPanel.Height = EmployerContractPanel.PanelHeight - 22; _employerPanel.Ticks.Visible = false;
        Controls.Add(_employerPanel);
        // 4.0.0 (Frank, 6 Dec 2026 10:48am): Email Apptrain sits on the page centre line (with the sent note when it shows).
        var appLeft = StudentUnitsHeader.CentreLeft(300);
        _completion.Bounds = new Rectangle(appLeft, _generate.Bottom + 10, 300, 32);
        _completionSent.Bounds = new Rectangle(appLeft + 300 + 10, _completion.Top, 400, 32);
        Controls.Add(_completion); Controls.Add(_completionSent);
        ClientSize = new Size(ClientSize.Width, ClientSize.Height + shift + 44);
        _completion.Click += async (_, _) => await CompletionAsync();
        _employerPanel.EmailEmployer.Visible = false;   // the employer email is on Teacher Home
    }

    private StudentsHost StudentsSettings()
    {
        try { return _session.Host.Students(); } catch { return new StudentsHost(); }
    }

    /// <summary>Called when the student has loaded (after letter-only mode is decided).</summary>
    private async Task ShowStudentsAsync()
    {
        var host = StudentsSettings();
        _employerPanel.Show(_profile, DateTime.Today, host.EndingSoonDays, null);
        // hidden unless every unit is ticked for the student's qualification, never in letter-only mode
        var show = host.CanSendCompletion && CompletionEmail.WhyNot(_profile, _qualification, _letterOnly) is null;
        _completion.Visible = show;
        _completionSent.Visible = false;
        if (!show || _session.Host.CompletionLog is not { } log) return;
        try
        {
            var latest = CompletionEmail.Latest(await log());
            if (latest.TryGetValue(StudentId.Normalize(_profile!.StudentId), out var sent)) ShowSent(sent);
        }
        catch (Exception ex) when (ex is not OperationCanceledException) { LeaLog.Write("Completion log read failed. " + ex.GetType().Name); }
    }

    private void ShowSent(CompletionSent sent)
    {
        _completionSent.Text = sent.Line;
        _completionSent.Visible = true;
        _completion.Text = "Send again";
        ArrangeApptrain();
    }

    private async Task CompletionAsync()
    {
        if (_profile is null) return;
        _completion.Enabled = false;
        try { if (await CompletionEmailFlow.SingleAsync(this, _session, _mail, _profile, _qualification) is { } sent) ShowSent(sent); }
        finally { _completion.Enabled = true; }
    }
}
