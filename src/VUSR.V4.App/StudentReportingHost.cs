using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>7.0.0: the pieces of Student Reporting that Electrotechnology Hub shows. The Student Reporting page (Teacher Home with the V3.2
/// Settings and Owner gates), and the Student Reporting panels that now live in Electrotechnology Hub Settings (one UI entry each).</summary>
public static class StudentReportingHost
{
    /// <summary>3.0.0 item 10 (Finalise Training Contract Completion): the student's names and emails from the roster, and the Exemplar card counts when Exemplar
    /// is set up. Profile is null when the Student ID is not on the roster. Cards is null when Exemplar is not set up or found nothing.</summary>
    /// <summary>13 Dec 2026: UnitsHtml is the Units requiring improvement list ("" when none, or when it could not be read).</summary>
    public sealed record FinaliseLookup(StudentProfile? Profile, int? Outstanding, int? NotVerified, int? Verified, string? LastCard, string CardsNote, string UnitsHtml = "");

    public static async Task<FinaliseLookup> FinaliseLookupAsync(AppSession session, string studentId, bool readExemplar = true)
    {
        var roster = new TeacherRoster(session.Store);
        await roster.ReloadAsync();
        var profile = roster.GetProfile(StudentId.Normalize(studentId));
        if (profile is null) return new(null, null, null, null, null, "");
        if (!readExemplar) return new(profile, null, null, null, null, "Exemplar is not read here.");
        try
        {
            var client = ExemplarSession.Get(session.Settings);
            if (!client.IsConfigured) return new(profile, null, null, null, null, ExemplarProfilingClient.NotConfiguredInstallation);
            var email = await ExemplarOverrides.GetAsync(session.Store, profile.StudentId) ?? profile.PersonalEmail;
            var l = await client.LookupStudentAsync(profile.GivenName, profile.FamilyName, email, studentId: profile.StudentId);
            if (!l.IsSuccessful) return new(profile, null, null, null, null, string.IsNullOrWhiteSpace(l.DetailText) ? l.StatusText : l.DetailText);
            var units = await UnitsRequiringImprovementHtmlAsync(session, profile, completionSection: true);   // 13 Dec 2026 (Frank): the same list as Profiling Correspondence
            return new(profile, l.MissingWeeks, l.SubmittedNotVerified, l.SubmittedEmployerVerified, l.LastCardFormatted, l.StatusText, units);
        }
        catch (Exception ex) { return new(profile, null, null, null, null, "Exemplar could not be read: " + ex.Message); }
    }

    /// <summary>13 Dec 2026 (Frank): the shared "Units requiring improvement:" list for one student, exactly as Email Profiling Correspondence
    /// and the Exemplar Profiling Outstanding Alert build it: the student's qualification, the Exemplar unit percentages, the saved unit
    /// ticks and guidance, ProfilingCorrespondence.ListedUnits then ProfilingCorrespondence.BuildUnitListHtml. "" when no unit is listed or
    /// Exemplar cannot be read (the rest of the email still goes). Read only.</summary>
    /// <remarks>With <paramref name="completionSection"/> the list comes inside the Training Contract Completion section (required
    /// thresholds and the units intro first, ProfilingCorrespondence.CompletionUnitsSectionHtml).</remarks>
    public static async Task<string> UnitsRequiringImprovementHtmlAsync(AppSession session, StudentProfile profile, bool completionSection = false)
    {
        try
        {
            var q = await QualificationForAsync(session, profile);
            var (snap, _, _) = await AuthorityToSitPrecheck.LoadProfilingAsync(session.Store, session.Settings, q, profile, profile.StudentId);
            var settings = await ProfilingCorrespondenceStore.LoadUnitsAsync(session.Store, q);
            var listed = ProfilingCorrespondence.ListedUnits(snap, settings, q);
            return completionSection
                ? ProfilingCorrespondence.CompletionUnitsSectionHtml((profile.GivenName + " " + profile.FamilyName).Trim(), listed, q)
                : ProfilingCorrespondence.BuildUnitListHtml(listed);
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            LeaLog.Write("Units requiring improvement list could not be built: " + ex.GetType().Name);
            return "";
        }
    }

    /// <summary>13 Dec 2026: fictional units for SAMPLE and Demo (ProfilingCorrespondence.SampleUnitsRequiringImprovement), drawn by the same builder.</summary>
    public static string SampleUnitsRequiringImprovementHtml(string studentName) =>
        ProfilingCorrespondence.CompletionUnitsSectionHtml(studentName, ProfilingCorrespondence.SampleUnitsRequiringImprovement(), Qualifications.Uee30820);

    /// <summary>The Student Reporting page body.</summary>
    public static Control Page(AppSession session) => new StudentReportingPage(session);

    /// <summary>4.0.0: the Import StudentOne Reports window from the Hub's overdue import alert, starting the chosen import.</summary>
    public static void OpenImports(AppSession session, bool agreements)
    {
        if (!session.Host.CanImportReports()) return;
        using var form = new Form { Text = "Import StudentOne Reports — Electrotechnology Hub", ClientSize = new Size(900, 640), StartPosition = FormStartPosition.CenterScreen };
        UiTheme.ApplyFormDefaults(form);
        var panel = new MonthlyImportsPanel(session, "Import StudentOne Reports") { Dock = DockStyle.Fill };
        form.Controls.Add(panel);
        form.Shown += (_, _) => panel.Start(agreements);
        form.ShowDialog();
    }

    /// <summary>4.0.0: the Student Reporting settings inside the Hub's Settings, Student reporting tab (Owner and Managers).</summary>
    public static Control SettingsEmbedded(AppSession session)
    {
        var f = new SettingsForm(session, embedded: true);
        f.Visible = true;
        SrDpi.Manage(f);
        return f;
    }

    /// <summary>1.1.0: the student's qualification, as Teacher Home resolves it for the Student units window (UEE30820 when unknown).</summary>
    public static async Task<QualificationDefinition> QualificationForAsync(AppSession session, StudentProfile? profile)
    {
        try { return (await QualificationStore.ResolveAsync(session.Store, profile?.Course)).Qualification; }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            LeaLog.Write("Qualification lookup failed; using UEE30820 rules. " + ex.GetType().Name);
            return Qualifications.Uee30820;
        }
    }

    /// <summary>1.1.0 (Authority to Sit applications): the pre-check of one student, with the Student units window's own data and rules.
    /// The profile and flags come from the same roster, the thresholds from the same settings list, the profiling from the same load.</summary>
    public static async Task<(StudentProfile? Profile, QualificationDefinition Qualification, AtsPrecheckResult Result)> PrecheckAsync(
        AppSession session, string studentId, AtsAssessment assessment, IReadOnlyList<UnitTickOverride> overrides,
        Func<(ProfilingSnapshot? Snapshot, string Detail, bool Configured)>? sampleProfiling = null)
    {
        var roster = new TeacherRoster(session.Store);
        await roster.ReloadAsync();
        var profile = roster.GetProfile(StudentId.Normalize(studentId));
        var q = await QualificationForAsync(session, profile);
        var thresholds = await LeaThresholdStore.LoadAsync(session.Store);
        var flags = AuthorityToSitPrecheck.WindowFlags(profile?.UnitFlags, q);
        var (snap, detail, _) = sampleProfiling is not null ? sampleProfiling()
            : profile is null ? (null, "Student not found.", false)
            : await AuthorityToSitPrecheck.LoadProfilingAsync(session.Store, session.Settings, q, profile, profile.StudentId);
        return (profile, q, AuthorityToSitPrecheck.Evaluate(flags, overrides, profile?.Address, assessment, snap, detail, thresholds, q));
    }

    /// <summary>1.1.0: the pre-check for several students with one roster and one thresholds read (the Authority to Sit applications page).
    /// Each student is checked exactly as <see cref="PrecheckAsync"/> does.</summary>
    public static async Task<IReadOnlyList<(StudentProfile? Profile, QualificationDefinition Qualification, AtsPrecheckResult? Result)>> PrecheckManyAsync(
        AppSession session, IReadOnlyList<(string StudentId, AtsAssessment Assessment)> items,
        Func<string, Task<IReadOnlyList<UnitTickOverride>>> overrides,
        Func<string, QualificationDefinition, (ProfilingSnapshot? Snapshot, string Detail, bool Configured)>? sampleProfiling = null)
    {
        var roster = new TeacherRoster(session.Store);
        await roster.ReloadAsync();
        var thresholds = await LeaThresholdStore.LoadAsync(session.Store);
        var list = new List<(StudentProfile?, QualificationDefinition, AtsPrecheckResult?)>();
        foreach (var (id, assessment) in items)
        {
            var profile = string.IsNullOrWhiteSpace(id) ? null : roster.GetProfile(StudentId.Normalize(id));
            var q = await QualificationForAsync(session, profile);
            if (profile is null) { list.Add((null, q, null)); continue; }
            var flags = AuthorityToSitPrecheck.WindowFlags(profile.UnitFlags, q);
            // An override clears once the Unit Report shows the unit passed (the same rule as the Student units window).
            var own = await overrides(profile.StudentId);
            var expired = UnitTickOverrides.Expired(flags, own);
            foreach (var o in expired) await session.ClearUnitTickOverrideAsync(o);
            if (expired.Count > 0) own = own.Except(expired).ToList();
            var (snap, detail, _) = sampleProfiling is not null ? sampleProfiling(profile.StudentId, q)
                : await AuthorityToSitPrecheck.LoadProfilingAsync(session.Store, session.Settings, q, profile, profile.StudentId);
            list.Add((profile, q, AuthorityToSitPrecheck.Evaluate(flags, own, profile.Address, assessment, snap, detail, thresholds, q)));
        }
        return list;
    }

    /// <summary>1.1.0: opens the Student units window for the student (the same window, buttons and email draft as Student Reporting).</summary>
    public static async Task OpenStudentUnitsAsync(AppSession session, string studentId, StudentUnitsOptions? options, IWin32Window? owner = null)
    {
        var roster = new TeacherRoster(session.Store);
        await roster.ReloadAsync();
        var q = await QualificationForAsync(session, roster.GetProfile(StudentId.Normalize(studentId)));
        using var form = new StudentUnitsForm(session, StudentId.Normalize(studentId), null, q, options);
        SrDpi.Manage(form);
        form.ShowDialog(owner);
    }

    /// <summary>Opens or sends an Outlook item the same way the Student units window does: Display for a draft, MailItem.Send when sending directly.</summary>
    public static MailDispatchItem DeliverMail(AppSession session, MailDraft draft, bool sendDirectly, IMailSender? sender = null)
    {
        sender ??= TrainingHooks.DemoActive ? new DemoMailSender() : new OutlookMailSender();   // 3.0.0 item 14: simulated in Demo mode
        var install = new LocalInstallSettings { EmailDelivery = sendDirectly ? EmailDeliveryOptions.SendAutomatically : EmailDeliveryOptions.Generate };
        return MailDispatch.DeliverOne(sender, draft, install, session.IsTestMode);
    }

    /// <summary>4.0.0 Profiling attention: the bulk Create emails, delivered the way the single Email Profiling button delivers (this person's
    /// Student Reporting email delivery, which follows Users, Email send mode, and the SAMPLE test-mode guard).</summary>
    public static MailDispatchResult DeliverProfilingBulk(AppSession session, IReadOnlyList<MailDraft> drafts, IMailSender? sender = null)
    {
        session.ReloadInstallSettings();
        sender ??= TrainingHooks.DemoActive ? new DemoMailSender() : new OutlookMailSender();
        return MailDispatch.DeliverAll(sender, drafts, session.Install, session.IsTestMode);
    }

    /// <summary>The bulk confirmation, or null when none is asked (drafts, or "Ask before sending more than one email" off).</summary>
    public static string? ProfilingBulkConfirm(AppSession session, int count)
    {
        session.ReloadInstallSettings();
        return ProfilingAttention.ConfirmText(session.Install.SendAutomatically, session.Install.ConfirmBulkSend, count);
    }

    /// <summary>Settings › Profiling Units (test18 rows, with the qualification picker).</summary>
    public static Control ProfilingUnits(AppSession session, bool canEdit) => Scaled(new SavePanel(new ProfilingUnitsPanel(session), p => ((ProfilingUnitsPanel)p).SaveAsync(), canEdit,
        "Saved. The Profiling Correspondence email uses these units."));

    /// <summary>4.0.0 (6 Dec 9:21am): a Student Reporting screen shown in the Hub grows with Windows scaling.</summary>
    static Control Scaled(Control c) { SettingsLayout.WrapToWidth(c); SrDpi.Manage(c); return c; }   // 14 Dec 2026 (fixes): notes use the full width

    /// <summary>Settings › Student reporting › Email templates (SAR_EmailTemplates, including Profiling Correspondence).</summary>
    public static Control EmailTemplates(AppSession session, bool canEdit)
    {
        var panel = new EmailTemplatesPanel(session);
        if (!canEdit) ReadOnlyTree(panel);
        return Scaled(panel);
    }

    static void ReadOnlyTree(Control c)
    {
        foreach (Control child in c.Controls)
        {
            if (child is Button or TextBoxBase or CheckBox) child.Enabled = false;
            ReadOnlyTree(child);
        }
    }

    sealed class SavePanel : UserControl
    {
        public SavePanel(Control inner, Func<Control, Task> save, bool canEdit, string done)
        {
            Dock = DockStyle.Fill;
            BackColor = Color.White;
            var bar = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(12, 6, 12, 6) };
            var status = new Label { AutoSize = true, Padding = new Padding(0, 8, 12, 0) };
            var button = UiTheme.PrimaryButton("Save");
            button.Width = 110;
            button.Enabled = canEdit;
            button.Click += async (_, _) =>
            {
                button.Enabled = false;
                try { await save(inner); status.Text = done; }
                catch (Exception ex) { status.Text = "Not saved: " + LeaLog.Sanitize(ex.Message); }
                finally { button.Enabled = canEdit; }
            };
            bar.Controls.Add(button);
            bar.Controls.Add(status);
            if (!canEdit) { ReadOnlyTree(inner); status.Text = "View only (your access to this Settings tab)."; }
            Controls.Add(inner);
            Controls.Add(bar);
        }
    }

    /// <summary>Teacher Home inside a scrolling page, as wide as the page (14 Dec 2026, at least its V3.2 width). The UL button opens the V3.2 password gate (built-in default
    /// passwords kept): the Settings password opens the Student Reporting settings, the Owner password the owner console, which also
    /// needs the Electrotechnology Hub role.</summary>
    internal sealed class StudentReportingPage : UserControl
    {
        readonly AppSession _session;
        readonly TeacherHomePanel _home;

        public StudentReportingPage(AppSession session)
        {
            _session = session;
            Dock = DockStyle.Fill;
            AutoScroll = true;
            AutoScrollMargin = new Size(0, 24);   // V4 update (19 Dec 2026): room under Submit when scrolled to the bottom
            BackColor = SystemColors.GradientActiveCaption;
            _home = new TeacherHomePanel(session) { Location = new Point(0, 0) };
            _home.BindShellActions(OpenSettings, OpenOwner);
            Controls.Add(_home);
            Load += async (_, _) => await _home.ConnectOnStartupAsync();   // 19 Dec 2026: connect and load, retrying a failed first connection automatically
            SrDpi.Manage(this);   // 4.0.0 (6 Dec 9:21am): Teacher Home, resit rows and the inline report grow with Windows scaling
        }

        /// <summary>V4 update (19 Dec 2026): the email delivery indicator on Teacher Home (after login, logout or Settings).</summary>
        internal void RefreshEmailDeliveryIndicator() { if (!_home.IsDisposed) _home.RefreshEmailDeliveryIndicator(); }

        /// <summary>V4 update (19 Dec 2026): reloads the roster and status on Teacher Home (after Settings closes).</summary>
        internal void RefreshStatus() { if (!_home.IsDisposed) _home.RefreshStatus(); }

        internal TeacherHomePanel Home => _home;

        protected override void OnSizeChanged(EventArgs e)
        {
            base.OnSizeChanged(e);
            FitHome();
        }

        bool _fitting;
        bool _scrollRefreshQueued;

        /// <summary>14 Dec 2026 (fixes): the page and everything on it paint together in one buffer (WS_EX_COMPOSITED), so going to the page,
        /// changing student or showing the inline report no longer flickers control by control. The page has no web views (previews open
        /// in their own windows), which composited painting does not suit.</summary>
        protected override CreateParams CreateParams
        {
            get { var cp = base.CreateParams; cp.ExStyle |= SrPaint.WsExComposited; return cp; }
        }

        /// <summary>14 Dec 2026 (Frank, Mockup A approved): the page fills the Hub page width (at least its 100% width at the current
        /// scale, below that it scrolls sideways as before). Runs after every layout, so after a window resize and after SrDpi has placed
        /// the page at a new scale (a live scaling change ends with the same layout as a fresh start).</summary>
        protected override void OnLayout(LayoutEventArgs e)
        {
            base.OnLayout(e);
            FitHome();
        }

        protected override void OnVisibleChanged(EventArgs e)
        {
            base.OnVisibleChanged(e);
            FitHome();
        }

        /// <summary>19 Dec 2026 (Frank: still no scroll bar, Notes and Submit cut off): Teacher Home is always as tall as its lowest visible
        /// control plus padding, and the page's scroll area is set explicitly to that height, so a vertical scroll bar appears whenever the
        /// window is shorter than the page, whatever the layout or scaling did to the sizes.</summary>
        internal const int BottomPadding = 28;

        /// <summary>19 Dec 2026 (Frank: Student Unit Report had 2 scroll bars): true while the inline Student Unit Report is open on this page.
        /// The report scrolls itself, so the page's own scroll bar stays off until Close.</summary>
        internal bool InlineReportOpen => Controls.OfType<StudentUnitsInlineHost>().Any();

        internal void EnsureScrollExtent()
        {
            if (_home is null || _home.IsDisposed) return;
            if (InlineReportOpen)
            {
                if (AutoScrollMinSize != Size.Empty) AutoScrollMinSize = Size.Empty;
                if (AutoScroll) AutoScroll = false;
                return;
            }
            if (!AutoScroll) AutoScroll = true;
            var k = _home.LayoutScale;
            var pad = (int)Math.Round(BottomPadding * k);
            var bottom = 0;
            foreach (Control c in _home.Controls)
                if (c.Visible) bottom = Math.Max(bottom, c.Bottom);
            var need = bottom + pad;
            if (_home.Height < need) _home.Height = need;
            var min = new Size(Math.Max(_home.Right, 0), _home.Bottom + pad);
            if (AutoScrollMinSize != min) AutoScrollMinSize = min;
        }

        /// <summary>The mouse wheel scrolls the page up and down wherever the pointer is, unless the control under it scrolls itself.</summary>
        internal bool ScrollByWheel(int delta, Point screenPoint)
        {
            if (!AutoScroll || !VerticalScroll.Visible || !IsHandleCreated) return false;
            if (!RectangleToScreen(ClientRectangle).Contains(screenPoint)) return false;
            for (Control? c = GetChildAtPoint(PointToClient(screenPoint)); c is not null; c = c.GetChildAtPoint(c.PointToClient(screenPoint)))
            {
                if (c is TextBoxBase { Multiline: true } tb && tb.PreferredHeight > tb.ClientSize.Height) return false;   // Notes scrolls itself when its text is long
                if (c is ScrollableControl { AutoScroll: true } sc && sc.VerticalScroll.Visible && !ReferenceEquals(sc, this)) return false;
                if (c is ListBox or ListView or DataGridView or ComboBox) return false;
            }
            var lines = SystemInformation.MouseWheelScrollLines;
            var step = (lines < 0 ? ClientSize.Height : Math.Max(1, lines) * 24);
            var y = -AutoScrollPosition.Y - Math.Sign(delta) * step * Math.Max(1, Math.Abs(delta) / 120);
            AutoScrollPosition = new Point(-AutoScrollPosition.X, Math.Max(0, y));
            return true;
        }

        internal void FitHome()
        {
            if (_fitting || _home is null || _home.IsDisposed) return;   // layout can run while the page is still being built
            _fitting = true;
            try
            {
                // 14 Dec 2026 (Frank: shrink the right column to fit the window, no sideways scrolling): the page takes the window width while
                // the left column fits (the right column shrinks, or moves below); only below that it keeps its design width and scrolls sideways.
                var k = _home.LayoutScale;
                var leftFits = (int)Math.Round(StudentReportingFit.LeftFitsWidth * k, MidpointRounding.AwayFromZero);
                var client = ClientSize.Width;
                var w = Math.Max(client, leftFits);   // narrower than the left column with its margins: the page keeps that width and scrolls sideways
                if (_home.Width != w) _home.Width = w;
                _home.ArrangeFullWidth();
                // the vertical scroll bar (or the page growing taller when the right column moves below) can narrow the client afterwards
                if (ClientSize.Width != client && ClientSize.Width >= leftFits)
                {
                    w = ClientSize.Width;
                    if (_home.Width != w) _home.Width = w;
                    _home.ArrangeFullWidth();
                }
                EnsureScrollExtent();
            }
            finally
            {
                _fitting = false;
                // a page that shrank or grew must resize the scroll area too, otherwise the old sideways scroll bar stays or the grown page cannot be scrolled to
                if (IsHandleCreated && DisplayRectangle.Width != Math.Max(ClientSize.Width, _home is null ? 0 : _home.Right))
                {
                    if (!_scrollRefreshQueued)
                    {
                        _scrollRefreshQueued = true;
                        BeginInvoke(new Action(() =>
                        {
                            _scrollRefreshQueued = false;
                            if (!IsDisposed) PerformLayout();
                        }));
                    }
                }
            }
        }

        void OpenSettings()
        {
            using var form = new SettingsForm(_session);
            form.ShowDialog(FindForm());
            _session.ReloadSettings();
            _home.RefreshStatus();
        }

        async void OpenOwner()
        {
            await Task.Yield();
            if (!_session.Host.CanImportReports())
            {
                MessageBox.Show(this, "Only people with the \"Can import StudentOne reports\" tick can import. Ask the Owner or a Manager.", "Import StudentOne Reports", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            // 4.0.0: Import StudentOne Reports (the two imports only), shown to people with the tick. No password.
            using var form = new Form { Text = "Import StudentOne Reports — Electrotechnology Hub", ClientSize = new Size(900, 640), StartPosition = FormStartPosition.CenterParent };
            UiTheme.ApplyFormDefaults(form);
            form.Controls.Add(new MonthlyImportsPanel(_session, "Import StudentOne Reports") { Dock = DockStyle.Fill });
            form.ShowDialog(FindForm());
            _home.RefreshStatus();
        }
    }
}
