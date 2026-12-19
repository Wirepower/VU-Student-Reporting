using System.Drawing;
using System.Globalization;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

public sealed partial class TeacherHomePanel
{
    private bool IsEmploymentSubmitBlocked() =>
        _notEmployed.Checked || _incorrectEmployment.Checked;

    private void UpdateStage5ButtonVisibility()
    {
        var selected = CurrentStudent() is not null;
        _amendExemplar.Visible = selected;
        _notEmployed.Visible = selected;
        _incorrectEmployment.Visible = selected;
        if (!selected)
        {
            _unemployedSince.Visible = false;
            _unemployedWarning.Visible = false;
        }
    }

    private void HideEmployment()
    {
        _syncingEmployment = true;
        _notEmployed.Checked = false;
        _incorrectEmployment.Checked = false;
        _syncingEmployment = false;
        _unemployedSince.Text = "";
        _unemployedSince.Visible = false;
        _unemployedWarning.Text = "";
        _unemployedWarning.Visible = false;
        UpdateStage5ButtonVisibility();
        ApplyDisplayMode();
    }

    private void ShowEmployment(StudentProfile profile)
    {
        var unemployed = string.Equals(profile.EmploymentStatus, SpecialEmails.EmploymentStatusUnemployed, StringComparison.OrdinalIgnoreCase);
        var incorrect = string.Equals(profile.EmploymentStatus, SpecialEmails.EmploymentStatusIncorrectDetails, StringComparison.OrdinalIgnoreCase);
        _syncingEmployment = true;
        _notEmployed.Checked = unemployed;
        _incorrectEmployment.Checked = incorrect;
        _syncingEmployment = false;
        ApplyEmploymentVisuals(unemployed, profile.DateOfUnemployment);
        UpdateStage5ButtonVisibility();
        ApplyDisplayMode();
    }

    private void ApplyEmploymentVisuals(bool unemployed, DateTime? since)
    {
        var au = CultureInfo.GetCultureInfo("en-AU");
        if (unemployed && since.HasValue)
        {
            _unemployedSince.Text = "Unemployed since: " + since.Value.ToString("dd/MM/yyyy", au);
            _unemployedSince.Visible = true;
            if (DateTime.Today >= since.Value.Date.AddMonths(6))
            {
                _unemployedWarning.Text = SpecialEmails.UnemploymentSixMonthWarning;
                _unemployedWarning.Visible = true;
            }
            else
            {
                _unemployedWarning.Text = "";
                _unemployedWarning.Visible = false;
            }
        }
        else
        {
            _unemployedSince.Text = "";
            _unemployedSince.Visible = false;
            _unemployedWarning.Text = "";
            _unemployedWarning.Visible = false;
        }
    }

    private async Task OnNotEmployedChangedAsync()
    {
        if (_syncingEmployment) return;
        var item = CurrentStudent();
        var profile = item is null ? null : _roster.GetProfile(item.StudentId);
        if (profile is null)
        {
            _syncingEmployment = true;
            _notEmployed.Checked = false;
            _syncingEmployment = false;
            return;
        }

        try
        {
            if (_notEmployed.Checked)
            {
                var date = PromptUnemploymentDate();
                if (date is null)
                {
                    _syncingEmployment = true;
                    _notEmployed.Checked = false;
                    _syncingEmployment = false;
                    ApplyEmploymentVisuals(false, null);
                    ApplyDisplayMode();
                    return;
                }

                var notified = MessageBox.Show(this, SpecialEmails.AppTrainNotifiedPrompt, "App-Train notification",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;
                _syncingEmployment = true;
                _incorrectEmployment.Checked = false;
                _syncingEmployment = false;
                await EmploymentStatusStore.SaveAsync(_session.Store, profile.StudentId, SpecialEmails.EmploymentStatusUnemployed, date);
                ApplyEmploymentVisuals(true, date);
                ApplyDisplayMode();
                if (!notified)
                    await DisplayDraftAsync(SpecialEmails.UnemploymentNotificationDraft(
                        profile, date.Value, await EmailDirectory.LoadAddressesAsync(_session.Store), AppVersion.Current,
                        signature: null,
                        choice: await EmailSignature.LoadChoiceAsync(_session.Store, _session.Settings, AppVersion.Current)));
            }
            else
            {
                if (MessageBox.Show(this, SpecialEmails.UnemployedUncheckPrompt, "Student not employed",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                {
                    _syncingEmployment = true;
                    _notEmployed.Checked = true;
                    _syncingEmployment = false;
                    return;
                }
                await EmploymentStatusStore.ClearAsync(_session.Store, profile.StudentId);
                ApplyEmploymentVisuals(false, null);
                ApplyDisplayMode();
            }
            await ReloadRosterAsync();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "Could not save employment status: " + ex.Message, "Employment status", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            await ReloadRosterAsync();
            ShowSelectedStudent();
        }
    }

    private async Task OnIncorrectEmploymentChangedAsync()
    {
        if (_syncingEmployment) return;
        var item = CurrentStudent();
        var profile = item is null ? null : _roster.GetProfile(item.StudentId);
        if (profile is null)
        {
            _syncingEmployment = true;
            _incorrectEmployment.Checked = false;
            _syncingEmployment = false;
            return;
        }

        try
        {
            if (_incorrectEmployment.Checked)
            {
                _syncingEmployment = true;
                _notEmployed.Checked = false;
                _syncingEmployment = false;
                await EmploymentStatusStore.SaveAsync(_session.Store, profile.StudentId, SpecialEmails.EmploymentStatusIncorrectDetails, null);
                ApplyEmploymentVisuals(false, null);
                ApplyDisplayMode();
                MessageBox.Show(this,
                    "Please note that alterations, can take up to 14 days. As these are made on Student ONE database which can take time for it to update.",
                    "Incorrect employment details", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                if (MessageBox.Show(this, SpecialEmails.IncorrectDetailsUncheckPrompt, "Incorrect employment details",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                {
                    _syncingEmployment = true;
                    _incorrectEmployment.Checked = true;
                    _syncingEmployment = false;
                    return;
                }
                await EmploymentStatusStore.ClearAsync(_session.Store, profile.StudentId);
                ApplyDisplayMode();
            }
            await ReloadRosterAsync();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "Could not save employment status: " + ex.Message, "Employment status", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            await ReloadRosterAsync();
            ShowSelectedStudent();
        }
    }

    private DateTime? PromptUnemploymentDate()
    {
        using var prompt = new Form
        {
            Text = "Date of unemployment",
            StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false,
            MinimizeBox = false,
            ClientSize = new Size(360, 140),
            AutoScaleMode = AutoScaleMode.None
        };
        UiTheme.ApplyFormDefaults(prompt);
        var lbl = new Label { AutoSize = false, Location = new Point(12, 12), Size = new Size(336, 40), Text = "Enter the date the student was no longer employed:" };
        var dt = new DateTimePicker { Location = new Point(12, 58), Size = new Size(336, 23), Format = DateTimePickerFormat.Short, Value = DateTime.Today };
        var ok = new Button { Text = "OK", DialogResult = DialogResult.OK, Location = new Point(192, 95), Size = new Size(75, 28) };
        var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, Location = new Point(273, 95), Size = new Size(75, 28) };
        prompt.Controls.AddRange(new Control[] { lbl, dt, ok, cancel });
        prompt.AcceptButton = ok;
        prompt.CancelButton = cancel;
        SrDpi.Manage(prompt);   // 4.0.0 (6 Dec 9:21am): scaled with the screen by SrDpi
        return prompt.ShowDialog(this) == DialogResult.OK ? dt.Value.Date : null;
    }

    private async Task RefreshProfilingStatusAsync(StudentProfile profile, CancellationToken cancellationToken = default)
    {
        void Ui(Action action)
        {
            if (IsDisposed) return;
            if (InvokeRequired) BeginInvoke(action);
            else action();
        }

        Ui(() =>
        {
            _profilingApiLabel.Visible = true;
            _profilingStatus.Visible = true;
            _profilingStatus.Text = "Checking...";
            _profilingStatus.ForeColor = Color.SteelBlue;
            _profilingAlert.Visible = false;
        });

        var client = ExemplarSession.Get(_session.Settings);
        var email = await ExemplarOverrides.GetAsync(_session.Store, profile.StudentId, cancellationToken).ConfigureAwait(false)
                    ?? profile.PersonalEmail;
        cancellationToken.ThrowIfCancellationRequested();
        var lookup = await client.LookupStudentAsync(profile.GivenName, profile.FamilyName, email, cancellationToken, profile.StudentId).ConfigureAwait(false);
        if (ExemplarNotFoundFlow.ShouldPrompt(lookup))
        {
            lookup = await ExemplarNotFoundFlow.PromptSaveAndRetryAsync(
                _session.Store,
                profile.StudentId,
                profile.GivenName,
                profile.FamilyName,
                lookup,
                email,
                (message, title, initial) =>
                {
                    if (IsDisposed) return "";
                    if (InvokeRequired)
                        return (string?)Invoke(() => PromptProfilingEmail(message, title, initial)) ?? "";
                    return PromptProfilingEmail(message, title, initial) ?? "";
                },
                async (first, last, retryEmail, token) =>
                {
                    Ui(() =>
                    {
                        _profilingStatus.Text = ExemplarNotFoundFlow.RetryStatus;
                        _profilingStatus.ForeColor = Color.SteelBlue;
                    });
                    return await client.LookupStudentAsync(first, last, retryEmail, token, profile.StudentId).ConfigureAwait(false);
                }).ConfigureAwait(false);
        }

        if (!string.IsNullOrWhiteSpace(lookup.DetailText))
            ExemplarLog.Write("status=" + lookup.StatusText + " detail=" + ExemplarLog.Sanitize(lookup.DetailText));

        Ui(() =>
        {
            if (cancellationToken.IsCancellationRequested || IsDisposed) return;
            _profilingApiLabel.Visible = true;
            _profilingStatus.Visible = true;
            if (lookup.IsSuccessful)
            {
                _profilingStatus.Text = "Connected";
                _profilingStatus.ForeColor = Color.DarkGreen;
                ShowCardSummary(lookup);
            }
            else
            {
                _profilingStatus.Text = ExemplarProfilingClient.LabelStatus(lookup);
                _profilingStatus.ForeColor = Color.Maroon;
                ShowCardSummary(null);
            }
            SetLookupForAlert(lookup);
        });

        if (lookup.IsSuccessful && !cancellationToken.IsCancellationRequested)
            await LoadUnitProgressForAlertAsync(profile, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>V3.2 InputBox: OK returns the text (blank skips), Cancel returns blank and leaves the status as not found.</summary>
    private string? PromptProfilingEmail(string message, string title, string? initialEmail)
    {
        using var prompt = new Form
        {
            Text = title,
            StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false,
            MinimizeBox = false,
            ShowInTaskbar = false,
            ClientSize = new Size(480, 200),
            AutoScaleMode = AutoScaleMode.None
        };
        UiTheme.ApplyFormDefaults(prompt);
        var lbl = new Label
        {
            AutoSize = false,
            Location = new Point(12, 12),
            Size = new Size(456, 88),
            Text = message
        };
        var box = new TextBox
        {
            Location = new Point(12, 108),
            Size = new Size(456, 23),
            Text = initialEmail ?? ""
        };
        var ok = new Button { Text = "OK", DialogResult = DialogResult.OK, Location = new Point(292, 148), Size = new Size(80, 32) };
        var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, Location = new Point(388, 148), Size = new Size(80, 32) };
        prompt.Controls.AddRange(new Control[] { lbl, box, ok, cancel });
        prompt.AcceptButton = ok;
        prompt.CancelButton = cancel;
        SrDpi.Manage(prompt);   // 4.0.0 (6 Dec 9:21am): scaled with the screen by SrDpi
        if (prompt.ShowDialog(this) != DialogResult.OK)
            return "";
        return box.Text;
    }

    private void ShowCardSummary(ExemplarProfileLookup? lookup)
    {
        var on = lookup is { IsSuccessful: true };
        _cardsLookup = lookup;
        RefreshSummary();   // 14 Dec 2026: Attendance and cards
        _cardsOutstandingLabel.Visible = on;
        _cardsOutstandingValue.Visible = on;
        _cardsNotVerifiedLabel.Visible = on;
        _cardsNotVerifiedValue.Visible = on;
        _cardsEmployerVerifiedLabel.Visible = on;
        _cardsEmployerVerifiedValue.Visible = on;
        _lastCardLabel.Visible = on;
        _lastCardValue.Visible = on;
        if (!on) return;
        _cardsOutstandingValue.Text = lookup!.MissingWeeks?.ToString() ?? "—";
        _cardsNotVerifiedValue.Text = lookup.SubmittedNotVerified?.ToString() ?? "—";
        _cardsEmployerVerifiedValue.Text = lookup.SubmittedEmployerVerified?.ToString() ?? "—";
        _lastCardValue.Text = string.IsNullOrWhiteSpace(lookup.LastCardFormatted) ? "—" : lookup.LastCardFormatted;
    }

    private async Task AmendExemplarEmailAsync()
    {
        var item = CurrentStudent();
        var profile = item is null ? null : _roster.GetProfile(item.StudentId);
        if (profile is null)
        {
            MessageBox.Show(this, "Select a student first.", "Exemplar profiling email", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var client = ExemplarSession.Get(_session.Settings);
        if (!client.IsConfigured)
        {
            MessageBox.Show(this, ExemplarProfilingClient.NotConfiguredInstallation, "Amend/Assign Exemplar profiling email", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var email = await ExemplarOverrides.GetAsync(_session.Store, profile.StudentId) ?? profile.PersonalEmail;
        var lookup = await client.LookupStudentAsync(profile.GivenName, profile.FamilyName, email, studentId: profile.StudentId);
        if (!lookup.IsConfigured)
        {
            MessageBox.Show(this, ExemplarProfilingClient.NotConfiguredInstallation, "Amend/Assign Exemplar profiling email", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        if (!lookup.IsSuccessful && !string.Equals(lookup.StatusText, "Student not found", StringComparison.OrdinalIgnoreCase))
        {
            MessageBox.Show(this, string.IsNullOrWhiteSpace(lookup.DetailText) ? lookup.StatusText : lookup.DetailText,
                "Amend/Assign Exemplar profiling email", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var current = email ?? "";
        var info = "Enter Exemplar Profiling email address associated to the student.";
        using var dlg = new Form
        {
            Text = "Exemplar profiling email",
            FormBorderStyle = FormBorderStyle.FixedDialog,
            StartPosition = FormStartPosition.CenterParent,
            MinimizeBox = false,
            MaximizeBox = false,
            ClientSize = new Size(540, 190),
            AutoScaleMode = AutoScaleMode.None
        };
        UiTheme.ApplyFormDefaults(dlg);
        var infoLbl = new Label { Left = 12, Top = 12, Width = 516, Height = 56, AutoSize = false, Text = info };
        var emailTb = new TextBox { Left = 12, Top = 74, Width = 516, Text = current };
        var save = new Button { Text = "Save", Left = 290, Top = 112, Width = 96, Height = 32, DialogResult = DialogResult.OK };
        var cancel = new Button { Text = "Cancel", Left = 392, Top = 112, Width = 96, Height = 32, DialogResult = DialogResult.Cancel };
        dlg.Controls.AddRange(new Control[] { infoLbl, emailTb, save, cancel });
        dlg.AcceptButton = save;
        dlg.CancelButton = cancel;
        SrDpi.Manage(dlg);   // 4.0.0 (6 Dec 9:21am): scaled with the screen by SrDpi
        if (dlg.ShowDialog(this) != DialogResult.OK) return;

        var saved = emailTb.Text.Trim();
        await ExemplarOverrides.SetAsync(_session.Store, profile.StudentId, saved);
        MessageBox.Show(this,
            string.IsNullOrWhiteSpace(saved)
                ? "Override cleared. Lookups will use the agreement email unless you save a profiling email again."
                : "Exemplar profiling email saved for this student.",
            "Exemplar profiling email", MessageBoxButtons.OK, MessageBoxIcon.Information);
        await RefreshProfilingStatusAsync(profile);
    }

    private async Task DisplayDraftAsync(MailDraft draft)
    {
        try
        {
            var delivered = MailDispatch.DeliverOne(_mail, draft, _session.Install, _session.IsTestMode);
            if (delivered.Outcome == MailDispatchOutcome.Failed)
                MessageBox.Show(this, delivered.Error ?? "The email could not be sent or opened as a draft.", "Outlook", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            else if (delivered.Outcome == MailDispatchOutcome.FailedThenDisplayed)
                MessageBox.Show(this, "The email could not be sent and was opened as a draft instead.", "Outlook", MessageBoxButtons.OK, MessageBoxIcon.Information);
            else if (delivered.Outcome == MailDispatchOutcome.Sent)
                MessageBox.Show(this, "Sent 1 email.", "Notice", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (MailUnavailableException ex)
        {
            MessageBox.Show(this, ex.Message, "Outlook", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "Unable to create Outlook email draft: " + ex.Message, "Email Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        await Task.CompletedTask;
    }
}
