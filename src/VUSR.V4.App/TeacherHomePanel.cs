using System.Drawing;
using System.Globalization;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

public sealed partial class TeacherHomePanel : UserControl
{
    private readonly AppSession _session;
    private readonly IMailSender _mail;
    private TeacherRoster _roster;
    private readonly ComboBox _blocks = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 280 };
    private readonly StudentTickDropDown _students = new();
    private StudentPickState _pick = StudentPickState.Empty;
    private string? _shownStudentId;
    private CancellationTokenSource? _profilingCts;
    private bool _alertLookupOk;
    private int? _alertMissingWeeks;
    private ProfilingSnapshot? _alertProfiling;
    private IReadOnlyDictionary<string, bool>? _alertFlags;
    private readonly TextBox _search = new() { Width = 140, BorderStyle = BorderStyle.FixedSingle };
    private readonly Label _dates = new() { AutoSize = true, MaximumSize = new Size(700, 0) };
    private readonly Label _resit = new() { AutoSize = true, MaximumSize = new Size(700, 0), ForeColor = Color.Firebrick, Font = UiTheme.BannerFont };
    private readonly Label _profile = new() { AutoSize = true, MaximumSize = new Size(720, 0) };
    private readonly FlowLayoutPanel _units = new()
    {
        AutoScroll = true,
        WrapContents = true,
        Width = 700,
        Height = 220,
        BorderStyle = BorderStyle.FixedSingle,
        BackColor = Color.White
    };
    private readonly Label _unitAlert = new()
    {
        AutoSize = true,
        Font = UiTheme.BannerFont,
        MaximumSize = new Size(700, 0),
        Padding = new Padding(0, 4, 0, 4)
    };
    private readonly Button _checkUnits = UiTheme.SecondaryButton("Check Students Units");
    private readonly Button _amendExemplar = UiTheme.SecondaryButton("Amend/Assign Exemplar profiling email");
    private readonly Label _profilingStatus = new() { AutoSize = true, MaximumSize = new Size(700, 0), Padding = new Padding(0, 2, 0, 4) };
    private readonly CheckBox _notEmployed = new() { AutoSize = true, Text = "Student not currently employed" };
    private readonly CheckBox _incorrectEmployment = new() { AutoSize = true, Text = "Incorrect employment details on file" };
    private readonly Label _unemployedSince = new() { AutoSize = true, ForeColor = Color.DarkRed, Padding = new Padding(8, 6, 0, 0) };
    private readonly Label _unemployedWarning = new() { AutoSize = true, ForeColor = Color.Red, Font = UiTheme.BannerFont, MaximumSize = new Size(700, 0) };
    private bool _syncingEmployment;

    private readonly ComboBox _subjects = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 320 };
    private readonly ComboBox _teachers = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 280 };
    private readonly Label _teacherEmail = new() { AutoSize = true, Padding = new Padding(8, 6, 0, 0) };
    private readonly Label _dateLabel = new() { AutoSize = true, Text = "Date of occurrence:", Padding = new Padding(0, 6, 6, 0) };
    private readonly DateTimePicker _date = new() { Format = DateTimePickerFormat.Long, Width = 240, Value = DateTime.Today };
    private readonly Label _timeLabel = new() { AutoSize = true, Text = "Time (hh:mm AM/PM):", Padding = new Padding(0, 6, 6, 0) };
    private readonly TextBox _time = new() { Width = 120, BorderStyle = BorderStyle.FixedSingle };
    private readonly Label _attLabel = new() { AutoSize = true, Text = "Attendance/Punctuality:", Padding = new Padding(0, 6, 6, 0) };
    private readonly ComboBox _att = Combo("Satisfactory", "Not Satisfactory");
    private readonly Label _engLabel = new() { AutoSize = true, Text = "Classroom Engagement:", Padding = new Padding(0, 6, 6, 0) };
    private readonly ComboBox _eng = Combo("Satisfactory", "Not Satisfactory");
    private readonly Label _progLabel = new() { AutoSize = true, Text = "Course Progression:", Padding = new Padding(0, 6, 6, 0) };
    private readonly ComboBox _prog = Combo("Satisfactory", "Not Satisfactory");
    private readonly Label _unitLabel = new() { AutoSize = true, Text = "Unit:", Padding = new Padding(0, 6, 6, 0) };
    private readonly ComboBox _unit = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 420 };
    private readonly Label _passLabel = new() { AutoSize = true, Text = "Passed/Failed unit:", Padding = new Padding(0, 6, 6, 0) };
    private readonly ComboBox _pass = Combo("Competent", "Academically Complete", "Not Yet Competent");
    private readonly Label _notesLabel = new() { AutoSize = true, Text = "Notes:", Padding = new Padding(0, 6, 6, 0) };
    private readonly TextBox _notes = new() { Width = 500, Height = 60, Multiline = true, ScrollBars = ScrollBars.Vertical, BorderStyle = BorderStyle.FixedSingle };
    private readonly Button _submit = UiTheme.PrimaryButton("Submit");
    private readonly Label _autoSend = new()
    {
        AutoSize = false,
        Text = "Auto-send ON",
        ForeColor = Color.Firebrick,
        Visible = false
    };
    private readonly Button _investigation = UiTheme.SecondaryButton("Student Investigation");
    private readonly Button _preview = UiTheme.SecondaryButton("Preview email");
    private readonly Button _help = UiTheme.SecondaryButton("?");
    private readonly FlowLayoutPanel _noticeFields = new() { AutoSize = true, WrapContents = true, FlowDirection = FlowDirection.LeftToRight };
    /// <summary>14 Dec 2026 (Mockup A): the read-only right column and what it shows (all from data the page already reads).</summary>
    private readonly StudentSummaryPanel _summary = new();
    private QualificationDefinition? _summaryQ;
    private IReadOnlyList<string> _improvementCodes = [];
    private ExemplarProfileLookup? _cardsLookup;
    private RegisterAttendance? _registerCounts;

    private List<(string Name, string Email)> _teacherRows = new();
    private List<StudentListItem> _currentStudents = new();
    private bool _suppress;
    private IReadOnlyList<ResitReminder> _resitItems = Array.Empty<ResitReminder>();
    private string _resitGroup = "";
    private readonly ToolTip _resitTip = new();

    /// <summary>3.0.0 rebuild item 7: WinForms control names are their UI Automation ids, so guided training can outline them.</summary>
    private void NameForGuide()
    {
        Name = "SrTeacherHome";
        _blocks.Name = "SrBlockGroups"; _students.Name = "SrStudents"; _search.Name = "SrSearchStudentId"; _checkUnits.Name = "SrCheckStudentsUnits";
        _amendExemplar.Name = "SrAmendExemplar"; _notEmployed.Name = "SrNotEmployed"; _incorrectEmployment.Name = "SrIncorrectEmployment";
        _subjects.Name = "SrSubjects"; _teachers.Name = "SrTeachers"; _time.Name = "SrTime"; _att.Name = "SrAttendance"; _eng.Name = "SrEngagement";
        _prog.Name = "SrProgress"; _unit.Name = "SrUnit"; _pass.Name = "SrResult"; _notes.Name = "SrNotes"; _submit.Name = "SrSubmitReport";
        _investigation.Name = "SrInvestigation"; _preview.Name = "SrPreviewEmail"; _help.Name = "SrHelp";
    }

    internal TeacherHomePanel(AppSession session, IMailSender? mailSender = null)
    {
        NameForGuide();   // 3.0.0 rebuild item 7: UI Automation ids for guided training
        _session = session;
        _mail = mailSender ?? (TrainingHooks.DemoActive ? new DemoMailSender() : new OutlookMailSender());   // 3.0.0 item 14: simulated in Demo mode
        _roster = new TeacherRoster(session.Store);
        SetStyle(ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint, true);
        // 4.0.0 (6 Dec 9:21am): the page is built at its 100% layout with layout suspended until every control is placed. Windows Forms
        // autoscale is off. The Student Reporting page's SrDpi records every control at 100% and lays the page out at the screen's
        // scaling (125%, 150%, 175%, 200%), at start and after a live change.
        SuspendLayout();
        BuildV32Layout();
        BindRetry(RetryConnectionAsync);
        // 7.0.0 (inside Electrotechnology Hub): updates come with the Timetable, bugs go through the Timetable's Report bugs, and the page is not a
        // window to exit. The three standalone buttons are removed from the embedded Teacher Home.
        Controls.Remove(_exit);
        ApplyHubLook();   // 4.0.0: before the resit banner records where the rows below it sit
        InitEmployerPanel();   // 4.0.0 #27: moves the rows below it down, so it runs before InitResitBanner
        _amendExemplar.Click += async (_, _) => await AmendExemplarEmailAsync();
        // 7.0.0 (Frank Offer): the resit banner lists every booked resit on its own line. A passed one has its own Clear button.
        InitResitBanner();
        RememberFitBase();   // 14 Dec 2026: places for the fit-to-window arrangement
        _help.Click += async (_, _) => await ShowHelpAsync();
        _notEmployed.CheckedChanged += async (_, _) => await OnNotEmployedChangedAsync();
        _incorrectEmployment.CheckedChanged += async (_, _) => await OnIncorrectEmploymentChangedAsync();
        _submit.Click += async (_, _) => await SubmitAsync(previewOnly: false);
        _investigation.Click += async (_, _) => await InvestigationAsync();
        _checkUnits.Click += async (_, _) => await OpenStudentUnitsAsync();
        _session.AccessChanged += OnAccessChanged;
        _summary.FitChanged += (_, _) => { if (!_arrangingFit) ArrangeFullWidth(); };   // 14 Dec 2026: another qualification's unit names may need a wider column
        HideEmployment();

        _blocks.SelectedIndexChanged += async (_, _) => { if (!_suppress) await LoadStudentsAsync(); };
        _students.PickChanged += (_, change) => { if (!_suppress) OnStudentPickChanged(change); };
        InitProfilingAttentionMarks();   // 4.0.0 Profiling attention: marker text only
        foreach (var list in new[] { _blocks, _subjects, _teachers, _unit }) SrComboWidth.OpenAsWideAsLongest(list);   // 14 Dec 2026 (fixes)
        _subjects.SelectedIndexChanged += (_, _) => ApplyDisplayMode();
        _teachers.SelectedIndexChanged += (_, _) => { ShowTeacherEmail(); ApplyDisplayMode(); };
        void ReevaluateSubmit() => ApplyDisplayMode();
        _date.ValueChanged += (_, _) => ReevaluateSubmit();
        _time.TextChanged += (_, _) => ReevaluateSubmit();
        _att.SelectedIndexChanged += (_, _) => ReevaluateSubmit();
        _att.TextChanged += (_, _) => ReevaluateSubmit();
        _eng.SelectedIndexChanged += (_, _) => ReevaluateSubmit();
        _eng.TextChanged += (_, _) => ReevaluateSubmit();
        _prog.SelectedIndexChanged += (_, _) => ReevaluateSubmit();
        _prog.TextChanged += (_, _) => ReevaluateSubmit();
        _pass.SelectedIndexChanged += (_, _) => ReevaluateSubmit();
        _pass.TextChanged += (_, _) => ReevaluateSubmit();
        _notes.TextChanged += (_, _) => ReevaluateSubmit();
        _unit.SelectedIndexChanged += (_, _) =>
        {
            if (_unit.SelectedItem is string item)
            {
                var parts = item.Split(new[] { " - " }, 2, StringSplitOptions.None);
                _unit.Tag = parts.Length > 0 ? parts[0].Trim() : "";
                _unit.AccessibleDescription = parts.Length > 1 ? parts[1].Trim() : "";
            }
            ApplyDisplayMode();
        };

        ApplyDisplayMode();
        ResumeLayout(false);   // 4.0.0 review 6 Dec (DPI): scales every control at once (see SuspendLayout above)
        PerformLayout();
    }

    /// <summary>4.0.0 review 6 Dec (DPI): the scale Windows Forms applied to this page (1 at 100%, 1.5 at 150%). Rows built after the page
    /// was scaled (resit reminders) use it so they match the scaled page.</summary>
    internal double LayoutScale => SrDpi.ScaleOf(this);

    public async void RefreshStatus() => await ReloadRosterAsync();

    public async Task ReloadRosterAsync() => await ReloadRosterAsync(runCheck: true);

    async Task ReloadRosterAsync(bool runCheck)
    {
        try { RefreshImportAccess(); } catch { /* button visibility only */ }
        try
        {
            // Load the Agreements list first so the drop lists and the status are not left on Checking
            // while a SharePoint structure check is still running.
            try
            {
                if (await _session.Store.ExistsAsync(SharePointSchema.StudentLogs))
                    await StudentLogsSideEffects.ResetApptrainDataAsync(_session.Store);
            }
            catch { /* start-up reset should not block the screen */ }

            _roster = new TeacherRoster(_session.Store);
            await _roster.ReloadAsync();
            RefreshSharePointBadge(_roster.LiveRosterError(!_session.IsTestMode));
            var au = CultureInfo.GetCultureInfo("en-AU");
            if (_roster.StudentDatabaseDate is { } studentDate)
            {
                _dbDate.Text = studentDate.ToString("dd/MM/yyyy", au);
                _dbCurrentLabel.Visible = true;
                _dbDate.Visible = true;
                _dbCurrent.Visible = true;
            }
            else
            {
                _dbDate.Text = "";
                _dbCurrentLabel.Visible = false;
                _dbDate.Visible = false;
                _dbCurrent.Visible = false;
            }

            _suppress = true;
            var selectedBlock = _blocks.SelectedItem?.ToString();
            _blocks.Items.Clear();
            // 7.0.0: the teacher's own block groups (from the Timetable sessions) are listed first, and the first one is selected.
            var own = _session.Host.OwnGroups();
            // 2.0.0: UEE30820_TEST (the permanent test block group) is always listed. LiveRosterError still uses LiveBlockGroups().
            var groups = _roster.PickerBlockGroups();
            foreach (var block in BlockGroupOrder.OwnFirst(groups, own))
                _blocks.Items.Add(block);
            if (selectedBlock is not null && _blocks.Items.Contains(selectedBlock))
                _blocks.SelectedItem = selectedBlock;
            else if (_blocks.Items.Count > 0)
                _blocks.SelectedIndex = 0;
            _suppress = false;

            await LoadLookupsAsync();
            await LoadStudentsAsync();
            await LoadProfilingAttentionMarksAsync();   // 4.0.0: the saved list, no Exemplar call

            if (runCheck && !_session.IsTestMode)
            {
                try { _session.LastCheck ??= await _session.Provisioner.CheckAsync(); }
                catch (Exception ex) { RefreshSharePointBadge((_session.Host.SqlServer ? "Could not check the Student Reporting tables in SQL Server. " : "Could not check the SharePoint lists. ") + (ex.Message ?? "").Trim()); return; }
                RefreshSharePointBadge(_roster.LiveRosterError(!_session.IsTestMode));
            }
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            RefreshSharePointBadge("Could not load the student list. " + (ex.Message ?? "").Trim());
        }
        finally
        {
            if (string.Equals(_connectionStatus.Text, SharePointConnectionStatus.Checking(_session.Host.SqlServer), StringComparison.Ordinal))
                RefreshSharePointBadge(_roster.LiveRosterError(!_session.IsTestMode));
        }
    }

    private async Task LoadLookupsAsync()
    {
        var selectedSubject = _subjects.SelectedItem?.ToString();
        var selectedTeacher = _teachers.SelectedItem?.ToString();
        _subjects.Items.Clear();
        try
        {
            // 4.0.0 (Frank 6 Dec 12:11pm): Profiling Correspondence is offered here too, so ticked students can be sent it with Submit.
            foreach (var subject in ProfilingCorrespondenceBulk.TeacherSubjects(await EmailDirectory.LoadSubjectsAsync(_session.Store)))
                _subjects.Items.Add(subject);
        }
        catch { /* lists may not exist yet */ }
        if (selectedSubject is not null && _subjects.Items.Contains(selectedSubject))
            _subjects.SelectedItem = selectedSubject;

        _teachers.Items.Clear();
        _teacherRows = new List<(string Name, string Email)>();
        try
        {
            _teacherRows = (await EmailDirectory.LoadCertIiiTeachersAsync(_session.Store)).ToList();
            foreach (var teacher in _teacherRows)
                _teachers.Items.Add(teacher.Name);
        }
        catch { /* lists may not exist yet */ }
        if (selectedTeacher is not null && _teachers.Items.Contains(selectedTeacher))
            _teachers.SelectedItem = selectedTeacher;

        _unit.Items.Clear();
        IEnumerable<(string Code, string Title)> units = SharePointSchema.UnitCatalogue;
        try
        {
            if (await _session.Store.ExistsAsync(SharePointSchema.Uee30820Units))
            {
                var rows = await _session.Store.GetItemsAsync(SharePointSchema.Uee30820Units);
                if (rows.Count > 0)
                {
                    units = rows.Select(r => (
                        r.TryGetValue("Unit_Code", out var c) ? c?.ToString() ?? "" : "",
                        r.TryGetValue("Unit_Title", out var t) ? t?.ToString() ?? "" : ""
                    )).Where(u => u.Item1.Length > 0);
                }
            }
        }
        catch { /* fall back to the catalogue */ }
        var unitList = units.ToList();
        try
        {
            // test18: units of other qualifications are added after the UEE30820 list.
            foreach (var q in await QualificationStore.LoadAllAsync(_session.Store))
                foreach (var u in q.Units)
                    if (!unitList.Any(x => string.Equals(x.Code, u.Code, StringComparison.OrdinalIgnoreCase)))
                        unitList.Add((u.Code, u.Title));
        }
        catch { /* the UEE30820 list is enough */ }
        foreach (var unit in unitList)
            _unit.Items.Add(unit.Code + " - " + unit.Title);
        ShowTeacherEmail();
        ApplyDisplayMode();
    }

    /// <summary>2.0.0: the built-in test student in UEE30820_TEST is shown on live data too (SQL Server and SharePoint), so the
    /// permanent test block group can be used. It is only in that group, so real groups are unchanged.</summary>
    static IReadOnlyList<StudentListItem> LiveStudents(IReadOnlyList<StudentListItem> list) => list;

    private async Task LoadStudentsAsync()
    {
        await Task.CompletedTask;
        UpdateStudentsButtons();   // 4.0.0 #27 #45
        var block = _blocks.SelectedItem?.ToString() ?? "";
        _currentStudents = string.IsNullOrWhiteSpace(block)
            ? new List<StudentListItem>()
            : LiveStudents(_roster.StudentsInBlock(block)).ToList();
        var blockChanged = !string.Equals(_pick.BlockCode, block, StringComparison.OrdinalIgnoreCase);
        _suppress = true;
        _pick = _pick.WithStudents(_currentStudents, block, blockChanged);
        _students.SetState(_pick);
        _suppress = false;
        if (!_arrangingFit) ArrangeFullWidth();   // 14 Dec 2026 (fixes): a new list may need a wider student list
        ShowSelectedStudent();
    }

    /// <summary>3.0.0 AQ: a student ID that matched nobody but has an earlier Authority to Sit letter (authorised users only).</summary>
    private (string StudentId, EarlierLetterResult Found)? _formerStudent;
    internal (string StudentId, EarlierLetterResult Found)? FormerStudent => _formerStudent;

    /// <summary>The pick list under the Search student box, and its one line messages (14 Dec 2026, Mockup A).</summary>
    private StudentSearchPopup? _searchPopup;
    private bool _searchPopupSuppress;
    internal StudentSearchPopup SearchPopup
    {
        get
        {
            if (_searchPopup is not null) return _searchPopup;
            _searchPopup = new StudentSearchPopup();
            _searchPopup.Chosen += hit => OpenSearchHit(hit);
            return _searchPopup;
        }
    }

    internal void HideSearchPopup() { if (_searchPopup is { } p) p.HidePopup(); }

    /// <summary>19 Dec 2026 (Frank: select the student by mouse as well): the search box losing focus closes the list, unless the focus went
    /// because the mouse is pressing the list. The check runs after the current mouse message, so a click on a row still selects it.</summary>
    void OnSearchLostFocus()
    {
        if (_searchPopup is not { Visible: true }) return;
        if (!_search.IsHandleCreated) { HideSearchPopup(); return; }
        _search.BeginInvoke(new Action(() =>
        {
            if (IsDisposed || _searchPopup is not { Visible: true }) return;
            if (_search.Focused || _searchPopup.MouseIsOver) return;
            HideSearchPopup();
        }));
    }

    protected override void OnVisibleChanged(EventArgs e) { base.OnVisibleChanged(e); if (!Visible) HideSearchPopup(); }

    protected override void OnHandleDestroyed(EventArgs e)
    {
        base.OnHandleDestroyed(e);
        _session.AccessChanged -= OnAccessChanged;
        if (_searchPopup is { } p) { p.Dispose(); _searchPopup = null; }
    }

    /// <summary>Called as the text changes: two or more characters with at least one match show the pick list, anything else hides it.</summary>
    private void OnSearchTextChanged()
    {
        if (_searchPopupSuppress || !_search.IsHandleCreated) return;
        HideSearchPopup();
        var result = _roster.SearchStudents(_search.Text);
        if (!result.TooShort && result.Hits.Count > 0 && _search.Focused) SearchPopup.ShowList(_search, result, LayoutScale);
    }

    /// <summary>Up, Down, Enter and Esc in the search box. Enter opens the highlighted row of an open list; otherwise it is the Search button.</summary>
    private void OnSearchKeyDown(KeyEventArgs e)
    {
        var open = _searchPopup is { Open: true };
        switch (e.KeyCode)
        {
            case Keys.Down or Keys.Up:
                e.SuppressKeyPress = e.Handled = true;
                if (open) _searchPopup!.Move(e.KeyCode == Keys.Down ? 1 : -1);
                else OnSearchTextChanged();
                break;
            case Keys.Escape:
                if (_searchPopup is { Visible: true }) { e.SuppressKeyPress = e.Handled = true; HideSearchPopup(); }
                break;
            case Keys.Enter:
                e.SuppressKeyPress = e.Handled = true;
                if (open) _searchPopup!.ChooseSelected(); else RunSearch();
                break;
        }
    }

    private async void RunSearch()
    {
        HideSearchPopup();
        _formerStudent = null;
        var result = _roster.SearchStudents(_search.Text);
        if (result.TooShort)
        {   // 14 Dec 2026 (Mockup A): one character (or nothing) is too little to search by name or email
            SearchPopup.ShowTip(_search, StudentSearch.TooShortText, problem: false, LayoutScale);
            return;
        }
        if (result.Direct is { } direct) { OpenSearchHit(direct); return; }   // one student, or the full Student ID: opens straight away
        if (result.Hits.Count > 0) { SearchPopup.ShowList(_search, result, LayoutScale); return; }
        if (!StudentSearch.LooksLikeStudentId(_search.Text))
        {
            SearchPopup.ShowTip(_search, StudentSearch.NoMatchText, problem: true, LayoutScale);
            return;
        }
        {
            // 3.0.0 AQ (Frank, 21 Nov 2026 7:25pm): the usual message. An authorised user with an earlier letter or ATS record for the ID is
            // also told so and gets Check Students Units. Unauthorised users make no lookup at all. The search runs off the screen thread.
            // 14 Dec 2026: a typed Student ID that no current student has goes this way, exactly as before the new search.
            var id = StudentId.Normalize(_search.Text);
            var authority = SafeAuthority();
            string text;
            EarlierLetterResult found;
            if (!authority.Authorised || id.Length == 0) (text, found) = (FormerStudentSearch.NotFoundText, EarlierLetterResult.Empty);
            else
            {
                UseWaitCursor = true;
                try { (text, found) = await FormerStudentSearch.NotFoundAsync(authority, ct => Task.Run(() => _session.FindEarlierLettersAsync(id, ct))); }
                finally { UseWaitCursor = false; }
                if (IsDisposed) return;
            }
            if (found.Found) { _formerStudent = (id, found); UpdateCheckUnitsVisible(CurrentStudent() is not null); }
            MessageBox.Show(this, text, "Search", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }

    /// <summary>Opens a student found by the search: their block group is picked, then the student in it.</summary>
    internal void OpenSearchHit(StudentSearch.Hit hit)
    {
        HideSearchPopup();
        TrainingHooks.Fire(TrainingHook.SrSearchPick);   // 14 Dec 2026 (Demo mode only): a student opened from the Search student list or by its ID
        _formerStudent = null;
        _suppress = true;
        if (!string.IsNullOrWhiteSpace(hit.BlockGroupCode) && _blocks.Items.Contains(hit.BlockGroupCode))
            _blocks.SelectedItem = hit.BlockGroupCode;
        _suppress = false;
        _ = LoadStudentsThenSelect(hit.StudentId);
    }

    private async Task LoadStudentsThenSelect(string studentId)
    {
        await LoadStudentsAsync();
        if (_currentStudents.Any(s => s.StudentId == studentId))
        {
            _suppress = true;
            _pick = _pick.SelectOnly(studentId);
            _students.SetState(_pick);
            _suppress = false;
        }
        ShowSelectedStudent();
    }

    private StudentListItem? CurrentStudent() => _pick.Current;

    internal void RefreshSharePointBadge(string? loadError = null)
    {
        var text = SharePointConnectionStatus.Describe(
            _session.IsTestMode,
            _session.Host.ModeLabel,
            _session.Auth.IsSignedIn,
            _session.Settings.SharePointSiteUrl,
            _session.LastCheck,
            loadError ?? _roster.LiveRosterError(!_session.IsTestMode),
            _session.Host.SqlServer);
        var color = SharePointConnectionStatus.IsSample(text) ? Color.DarkOrange
            : SharePointConnectionStatus.IsConnected(text) ? Color.LimeGreen
            : Color.Firebrick;
        SetSharePointConnectionStatus(text, color);
    }

    /// <summary>19 Dec 2026 (Frank: "I have to hit retry when I load the app to connect to sql"): on launch the app connects the same way the
    /// Retry button does, and when the first (cold) connection fails it tries again by itself, up to <see cref="StartupAttempts"/> times with a
    /// short pause, before leaving the error and the Retry button.</summary>
    internal const int StartupAttempts = 4;
    internal static readonly int[] StartupRetryDelaysMs = [1500, 3000, 5000];

    internal async Task ConnectOnStartupAsync()
    {
        for (var attempt = 1; attempt <= StartupAttempts; attempt++)
        {
            await RetryConnectionAsync();
            if (IsDisposed) return;
            if (StartupConnected()) return;
            if (attempt < StartupAttempts)
            {
                SetSharePointConnectionStatus(SharePointConnectionStatus.Checking(_session.Host.SqlServer), Color.DimGray);
                await Task.Delay(StartupRetryDelaysMs[Math.Min(attempt - 1, StartupRetryDelaysMs.Length - 1)]);
                if (IsDisposed) return;
                if (_session.Store is CachingSiteStore cached) cached.Invalidate();   // read fresh after a failed first try
            }
        }
    }

    /// <summary>Connected, with the student list read without error.</summary>
    bool StartupConnected()
    {
        if (SharePointConnectionStatus.IsConnected(_connectionStatus.Text)) return true;
        // an empty but readable database (no block groups yet) is not a connection failure: do not keep retrying it
        return string.Equals(_roster.LiveRosterError(!_session.IsTestMode), TeacherRoster.NoImportedBlockGroups, StringComparison.Ordinal)
            && string.Equals(_connectionStatus.Text, TeacherRoster.NoImportedBlockGroups, StringComparison.Ordinal);
    }

    async Task RetryConnectionAsync()
    {
        SetSharePointConnectionStatus(SharePointConnectionStatus.Checking(_session.Host.SqlServer), Color.DimGray);
        try
        {
            if (!_session.IsTestMode && !_session.Auth.IsSignedIn)
            {
                try { await _session.Auth.SignInAsync(); }
                catch (Exception ex) { RefreshSharePointBadge("Could not sign in. " + (ex.Message ?? "").Trim()); return; }
            }
            if (!_session.IsTestMode)
            {
                try { _session.LastCheck = await _session.Provisioner.CheckAsync(); }
                catch (Exception ex) { RefreshSharePointBadge((_session.Host.SqlServer ? "Could not check the Student Reporting tables in SQL Server. " : "Could not check the SharePoint lists. ") + (ex.Message ?? "").Trim()); return; }
            }
            await ReloadRosterAsync(runCheck: false);
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            RefreshSharePointBadge((_session.Host.SqlServer ? "Could not check SQL Server. " : "Could not check SharePoint. ") + (ex.Message ?? "").Trim());
        }
        finally
        {
            if (string.Equals(_connectionStatus.Text, SharePointConnectionStatus.Checking(_session.Host.SqlServer), StringComparison.Ordinal))
                RefreshSharePointBadge(_roster.LiveRosterError(!_session.IsTestMode));
        }
    }

    private void ShowExemplarReadiness()
    {
        _profilingApiLabel.Visible = true;
        _profilingStatus.Visible = true;
        // Do not put Java paths, versions or login details on this label.
        if (string.IsNullOrWhiteSpace(_profilingStatus.Text) ||
            _profilingStatus.Text.Contains("Java", StringComparison.OrdinalIgnoreCase) ||
            _profilingStatus.Text.Contains("sign in", StringComparison.OrdinalIgnoreCase))
        {
            _profilingStatus.Text = "";
            _profilingStatus.ForeColor = Color.Black;
        }
        _profilingAlert.Visible = false;
    }

    private void OnStudentPickChanged(StudentPickChange change)
    {
        _pick = change.State;
        UpdateStudentsButtons();   // 4.0.0 #45 the ticked count
        // Ticks only update recipients (and the dropdown caption). Do not rebuild
        // chrome or start an Exemplar lookup while the list is open.
        if (change.ShouldRefreshDetails)
            ShowSelectedStudent();
    }

    // 7.0.0 (Frank Offer): every booked resit for the student, one line each. Passed ones have their own Clear button (teachers for
    // their own block groups, the Owner, Managers and Admins for any). Clear only hides the reminder. The banner grows up to
    // ResitMaxRows lines (the controls below move down) and scrolls when there are more.
    private readonly FlowLayoutPanel _resitPanel = new() { FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoScroll = true, Margin = Padding.Empty, Padding = Padding.Empty, BackColor = Color.Transparent };
    private Dictionary<Control, int> _belowResit = new();
    private int _baseHeight, _summaryBaseHeight;
    public const int ResitRowHeight = 24, ResitMaxRows = 3;
    const int ResitLeft = 8, ResitTop = 362, ResitWidth = 568, ResitBaseHeight = 20;   // 14 Dec 2026 (Mockup A): under Email Subject in the left column
    /// <summary>Banner height for a number of reminders: one row each, at most ResitMaxRows rows, then it scrolls.</summary>
    public static int ResitBannerHeight(int items) => items <= 0 ? 0 : Math.Min(items, ResitMaxRows) * ResitRowHeight;

    private void InitResitBanner()
    {
        _resit.Visible = false;
        AutomationIdOf(_resitPanel, "ResitBanner");
        _resitPanel.Location = new Point(ResitLeft, ResitTop - HubShift + _employerShift);
        _resitPanel.Size = new Size(ResitWidth, 0);
        Controls.Add(_resitPanel);
        _belowResit = Controls.Cast<Control>().Where(c => c != _resitPanel && c != _resit && c.Top > ResitTop - HubShift + _employerShift + 10).ToDictionary(c => c, c => c.Top);
        _baseHeight = Height;
        _summaryBaseHeight = _summary.Height;   // 14 Dec 2026: the right column grows with the resit rows, so it still ends with the left column
    }

    static void AutomationIdOf(Control c, string name) => c.Name = name;

    private void ShowResitBanner()
    {
        _resitPanel.SuspendLayout();
        foreach (Control c in _resitPanel.Controls.Cast<Control>().ToList()) c.Dispose();
        _resitPanel.Controls.Clear();
        // 1.0.0: the host decides per resit (own block group, or a unit the teacher taught that group). Without a host rule the old group rule applies.
        bool CanClearItem(ResitReminder r) => _session.Host.CanClearResit is { } rule ? rule(_resitGroup, r.Unit) : ResitReminders.CanClear(_session.Host.IsStaff(), _session.Host.OwnGroups(), _resitGroup);
        // 4.0.0 review 6 Dec (DPI): these rows are made after the page was scaled, so every size takes the page's scale (k).
        var k = LayoutScale;
        foreach (var item in _resitItems)
        {
            var withClear = item.Clearable && CanClearItem(item);
            var r = SrDpiLayout.Resit(_resitItems.Count, withClear, SystemInformation.VerticalScrollBarWidth, k);
            var row = new Panel { Width = r.RowWidth, Height = r.RowHeight, Margin = Padding.Empty, Padding = Padding.Empty };
            var label = new Label
            {
                Text = item.Label, AutoEllipsis = true, AutoSize = false, TextAlign = ContentAlignment.MiddleLeft, Font = UiTheme.BannerFont,
                ForeColor = Color.Firebrick, Location = new Point(0, 0), Size = new Size(r.LabelWidth, r.RowHeight)
            };
            _resitTip.SetToolTip(label, item.Label);
            row.Controls.Add(label);
            if (withClear)
            {
                var btn = new Button { Text = "Clear", Font = new Font("Segoe UI", 8.25F), Size = new Size(r.ClearWidth, r.ClearHeight), Location = new Point(r.ClearLeft, r.ClearTop), Tag = item.Key };
                Standard(btn);
                btn.Click += async (_, _) => await ClearResitAsync(item, btn);
                row.Controls.Add(btn);
            }
            _resitPanel.Controls.Add(row);
        }
        var banner = SrDpiLayout.Resit(_resitItems.Count, false, SystemInformation.VerticalScrollBarWidth, k);
        _resitPanel.Height = banner.BannerHeight;
        var extra = banner.Extra;
        // The tops and height were recorded at 100% (before the page was scaled), so they take the scale too.
        foreach (var (c, top) in _belowResit) c.Top = SrDpiLayout.Scaled(top, k) + extra;
        Height = SrDpiLayout.Scaled(_baseHeight, k) + extra;
        _summary.Height = SrDpiLayout.Scaled(_summaryBaseHeight, k) + extra;
        SetFitExtra(extra);
        ArrangeFullWidth();   // 14 Dec 2026: the fit-to-window arrangement again, with the resit rows
        MinimumSize = new Size(MinimumSize.Width, Height);
        _resitPanel.ResumeLayout();
    }

    private void ClearResitBanner() { _resitItems = Array.Empty<ResitReminder>(); _resitGroup = ""; ShowResitBanner(); }

    private async Task ClearResitAsync(ResitReminder item, Button btn)
    {
        btn.Enabled = false;
        try
        {
            if (!await ResitReminders.ClearAsync(_session.Store, item)) { btn.Enabled = true; return; }
            await _roster.ReloadAsync();
            _shownStudentId = null;
            ShowSelectedStudent();
        }
        catch (Exception ex)
        {
            btn.Enabled = true;
            MessageBox.Show(this, "Not cleared: " + ex.Message + Environment.NewLine + Environment.NewLine +
                "If the ResitReminderCleared column is missing, ask the Owner to run SharePoint setup once to add the ResitReminderCleared column.",
                "Resit reminder", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private void ShowSelectedStudent()
    {
        var item = CurrentStudent();
        if (item is not null) { TrainingHooks.Fire(TrainingHook.SrPickStudent); _formerStudent = null; }   // 3.0.0 item 14 (Demo mode only)
        if (item is null)
        {
            _shownStudentId = null;
            _profilingCts?.Cancel();
            ClearProfilingAlertInputs();
            ShowStudentChrome(false);
            _resit.Text = "";
            ClearResitBanner();
            _unitAlert.Text = "";
            _selectedStudent.Text = "";
            HideEmployment();
            UpdateStage5ButtonVisibility();
            ShowExemplarReadiness();
            ApplyDisplayMode();
            return;
        }

        var profile = _roster.GetProfile(item.StudentId);
        if (profile is null)
        {
            _shownStudentId = null;
            ShowStudentChrome(false);
            _resit.Text = "";
            ClearResitBanner();
            _unitAlert.Text = "";
            _selectedStudent.Text = "";
            HideEmployment();
            UpdateStage5ButtonVisibility();
            ApplyDisplayMode();
            return;
        }

        var focusChanged = !string.Equals(_shownStudentId, item.StudentId, StringComparison.OrdinalIgnoreCase);
        ShowStudentChrome(true);
        if (!focusChanged)
        {
            _alertFlags = profile.UnitFlags;
            ApplyProfilingAlert();
            ApplyDisplayMode();
            return;
        }

        _shownStudentId = item.StudentId;
        _summaryQ = null; _improvementCodes = []; _cardsLookup = null; _registerCounts = null;   // 14 Dec 2026: the right column starts again for this student
        ClearProfilingAlertInputs();
        _alertFlags = profile.UnitFlags;
        _resitItems = _session.Host.ResitOutcomeLine is { } outcome ? profile.Resits.Select(r => outcome(r.StudentId, r.Unit, r.ResitDate) is { } l ? r with { OutcomeLabel = l } : r).ToList() : profile.Resits;
        _resitGroup = profile.BlockGroupCode;
        _resit.Text = profile.ResitLabel ?? "";
        ShowResitBanner();
        ShowEmployment(profile);
        ShowEmployerPanel(profile);   // 4.0.0 #27
        UpdateStage5ButtonVisibility();
        ScheduleProfiling(profile);
        _selectedStudent.Text = profile.StudentId + " - " + profile.GivenName + " " + profile.FamilyName +
            (string.IsNullOrWhiteSpace(profile.PersonalEmail) ? "" : " - " + profile.PersonalEmail);
        _lateCount.Text = profile.LateArrival.ToString();
        _earlyCount.Text = profile.EarlyDeparture.ToString();
        _absentCount.Text = profile.Absent.ToString();
        _ = ShowRegisterCountsAsync(profile.StudentId);   // 6.0.0 EHA-125
        var status = CompletionRules.Evaluate(profile.UnitFlags);
        _unitAlert.Text = CompletionRules.AlertText(status);
        _unitAlert.ForeColor = Color.Red;
        ApplyDisplayMode();
        _ = LoadSummaryQualificationAsync(profile);
        RefreshSummary();
    }

    private void ScheduleProfiling(StudentProfile profile)
    {
        _profilingCts?.Cancel();
        _profilingCts = new CancellationTokenSource();
        var ct = _profilingCts.Token;
        var snapshot = profile;
        _ = RunProfilingAsync(snapshot, ct);
    }

    private async Task RunProfilingAsync(StudentProfile profile, CancellationToken cancellationToken)
    {
        try
        {
            await Task.Delay(300, cancellationToken).ConfigureAwait(false);
            await RefreshProfilingStatusAsync(profile, cancellationToken).ConfigureAwait(false);
        }
        catch (OperationCanceledException)
        {
            // A newer student is now focused.
        }
    }

    private AtsAuthority SafeAuthority()
    {
        try { return _session.Host.AtsAuthority() ?? AtsAuthority.None; }
        catch { return AtsAuthority.None; }
    }

    private async Task OpenStudentUnitsAsync()
    {
        var item = CurrentStudent();
        // 3.0.0 AQ: a former student found by Search Student ID (no current record). Opens Student units, letter-only when there is no unit data.
        if (item is null && _formerStudent is { } former && SafeAuthority().Authorised)
        {
            using var letterForm = new StudentUnitsForm(_session, former.StudentId, _mail, Qualifications.Uee30820, new StudentUnitsOptions { Earlier = former.Found });
            TrainingHooks.Fire(TrainingHook.SrFormerStudent);   // 3.0.0 AQ (Demo mode only)
            await ShowStudentUnitsInlineAsync(letterForm);
            return;
        }
        if (item is null)
        {
            MessageBox.Show(this, "Please select a student first.", "Student Units", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        // test18: Student Units follows the student's qualification (course code on the agreement). Unknown codes use UEE30820.
        QualificationDefinition qualification;
        try
        {
            var course = _roster.GetProfile(item.StudentId)?.Course;
            qualification = (await QualificationStore.ResolveAsync(_session.Store, course)).Qualification;
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            LeaLog.Write("Qualification lookup failed; using UEE30820 rules. " + ex.GetType().Name);
            qualification = Qualifications.Uee30820;
        }
        using var form = new StudentUnitsForm(_session, item.StudentId, _mail, qualification);
        if (!await ShowStudentUnitsInlineAsync(form)) return;
        await ReloadRosterAsync();
        ShowSelectedStudent();
    }

    /// <summary>4.0.0: opens Student Units inside the page. If the host fails, the home page is already restored and a message is shown.</summary>
    private void ClearProfilingAlertInputs()
    {
        _alertLookupOk = false;
        _alertMissingWeeks = null;
        _alertProfiling = null;
        _alertFlags = null;
        ApplyProfilingAlert();
    }

    private void ApplyProfilingAlert()
    {
        if (IsDisposed) return;
        // 4.0.0 (approved 7:45pm): not for a student whose profiling exception is in force (until the review date passes).
        void Go()
        {
            _profilingAlert.Visible = !ShownStudentExcepted && ExemplarProfilingAlert.ShouldShow(_alertLookupOk, _alertMissingWeeks, _alertProfiling, _alertFlags);
            RefreshSummary();   // 14 Dec 2026: the Why box uses the same inputs
            if (!_arrangingFit) ArrangeFullWidth();   // 14 Dec 2026 (Frank): the alert row takes a second line only while a wide alert would touch a button
        }
        if (InvokeRequired) BeginInvoke(Go);
        else Go();
    }

    private void SetLookupForAlert(ExemplarProfileLookup lookup)
    {
        _alertLookupOk = lookup.IsSuccessful;
        _alertMissingWeeks = lookup.MissingWeeks;
        ApplyProfilingAlert();
    }

    private void SetUnitsForAlert(ProfilingSnapshot? snapshot, IReadOnlyDictionary<string, bool>? flags)
    {
        if (snapshot is not null) _alertProfiling = snapshot;
        if (flags is not null) _alertFlags = flags;
        ApplyProfilingAlert();
    }

    private async Task LoadUnitProgressForAlertAsync(StudentProfile profile, CancellationToken cancellationToken)
    {
        try
        {
            var q = await StudentReportingHost.QualificationForAsync(_session, profile);
            cancellationToken.ThrowIfCancellationRequested();
            var (snap, _, _) = await AuthorityToSitPrecheck.LoadProfilingAsync(
                _session.Store, _session.Settings, q, profile, profile.StudentId);
            cancellationToken.ThrowIfCancellationRequested();
            // 14 Dec 2026 (Mockup A): the units requiring improvement, the same list as Email Profiling Correspondence (red in the units list)
            IReadOnlyList<string> improve = [];
            try
            {
                var settings = await ProfilingCorrespondenceStore.LoadUnitsAsync(_session.Store, q, cancellationToken);
                improve = ProfilingCorrespondence.ListedUnits(snap, settings, q).Select(u => u.Unit.Code).ToList();
            }
            catch (Exception ex) when (ex is not OperationCanceledException) { LeaLog.Write("Units requiring improvement for the units list could not be read: " + ex.GetType().Name); }
            cancellationToken.ThrowIfCancellationRequested();
            if (IsDisposed) return;
            void Go()
            {
                if (!string.Equals(_shownStudentId, profile.StudentId, StringComparison.OrdinalIgnoreCase)) return;
                _summaryQ = q;
                _improvementCodes = improve;
                SetUnitsForAlert(snap, _alertFlags ?? profile.UnitFlags);
            }
            if (InvokeRequired) BeginInvoke(Go);
            else Go();
        }
        catch (OperationCanceledException ignoredEx) { VUSR.SharePoint.Core.SrIgnored.Note("StudentReporting", "Handled and carried on (TeacherHomePanel.cs line 704)", ignoredEx); }
        catch (Exception ex)
        {
            LeaLog.Write("Profiling alert unit percentages could not be loaded: " + ex.GetType().Name);
        }
    }

    private async Task<bool> ShowStudentUnitsInlineAsync(StudentUnitsForm form)
    {
        try
        {
            void Sync()
            {
                if (form.IsDisposed) return;
                var (snap, flags) = form.AlertInputs();
                SetUnitsForAlert(snap, flags);
            }
            form.AlertInputsChanged += Sync;
            try
            {
                await StudentUnitsInline.ShowAsync(this, form);
                return true;
            }
            finally
            {
                form.AlertInputsChanged -= Sync;
            }
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            LeaLog.Write("Student Units could not open: " + ex.GetType().Name);
            MessageBox.Show(this, "Student Units could not open. " + LeaLog.Sanitize(ex.Message), "Student Units", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }
    }

    private static void SetVisible(Control control, bool on)
    {
        if (control.Visible != on)
            control.Visible = on;
    }

    private void ShowStudentChrome(bool on)
    {
        var listOn = on || _pick.Students.Count > 0;
        _selectStudentLabel.Visible = listOn;
        SetVisible(_students, listOn);
        _selectedGroup.Visible = on;
        if (!on) _employerPanel.Visible = false;
        _selectedStudent.Visible = on;
        _emailSubjectLabel.Visible = on;
        _subjects.Visible = on;
        _help.Visible = on;
        _teacherNameLabel.Visible = on;
        _teachers.Visible = on;
        _separator.Visible = on;
        if (!on)
        {
            UpdateCheckUnitsVisible(false);
            _amendExemplar.Visible = false;
            ShowCardSummary(null);
            _summary.Clear();
        }
    }

    /// <summary>14 Dec 2026 (Mockup A): fills the right column for the shown student from what the page already holds: the qualification, the
    /// unit ticks and Exemplar percentages the EXEMPLAR PROFILING ALERT! uses, the units requiring improvement, the card counts and the notice
    /// and register counts. Read only; ticks are changed in Check Students Units.</summary>
    private void RefreshSummary()
    {
        if (IsDisposed) return;
        var profile = _shownStudentId is { } id ? _roster.GetProfile(id) : null;
        if (profile is null || CurrentStudent() is null) { _summary.Clear(); return; }
        var flags = _alertFlags ?? profile.UnitFlags;
        var rows = StudentReportingSummary.Units(_summaryQ, flags, _alertProfiling, _improvementCodes);
        var reason = StudentReportingSummary.Reason(_alertLookupOk, _alertMissingWeeks, _alertProfiling, flags, _summaryQ, ShownStudentExcepted);
        var l = _cardsLookup;
        var attendance = StudentReportingSummary.Attendance(l is { IsSuccessful: true }, l?.MissingWeeks, l?.SubmittedNotVerified, l?.SubmittedEmployerVerified, l?.LastCardFormatted,
            profile.LateArrival, profile.EarlyDeparture, profile.Absent, _registerShown && _registerCounts is not null, _registerCounts?.Late ?? 0, _registerCounts?.Absent ?? 0);
        _summary.Show(rows, reason, attendance);
        TrainingHooks.Fire(TrainingHook.SrSummary);
    }

    /// <summary>14 Dec 2026: the student's qualification for the units list (the same lookup as Check Students Units, UEE30820 when unknown).</summary>
    private async Task LoadSummaryQualificationAsync(StudentProfile profile)
    {
        var q = await StudentReportingHost.QualificationForAsync(_session, profile);
        if (IsDisposed || !string.Equals(_shownStudentId, profile.StudentId, StringComparison.OrdinalIgnoreCase)) return;
        _summaryQ ??= q;
        RefreshSummary();
    }

    bool _registerShown;
    /// <summary>6.0.0 EHA-125 (attendance sync): this year's absent and late counts from the register marks, beside the notice counts
    /// (the notice counts and the history are not changed). Hidden when no register lists the student.</summary>
    private async Task ShowRegisterCountsAsync(string studentId)
    {
        _registerShown = false;
        _lateRegister.Visible = _absentRegister.Visible = false;
        if (_session.Host.RegisterAttendance is not { } source) return;
        RegisterAttendance? counts;
        try { counts = await source(studentId); }
        catch (Exception ex) when (ex is not OutOfMemoryException) { System.Diagnostics.Trace.TraceWarning("Student Reporting: the register counts could not be read: " + ex.Message); return; }
        if (IsDisposed || !string.Equals(_shownStudentId, studentId, StringComparison.OrdinalIgnoreCase)) return;
        _registerCounts = counts;
        if (counts is null) { ApplyDisplayMode(); RefreshSummary(); return; }
        _lateRegister.Text = $"Registers: {counts.Late}";
        _absentRegister.Text = $"Registers: {counts.Absent}";
        _registerTip.SetToolTip(_lateRegister, counts.Detail); _registerTip.SetToolTip(_absentRegister, counts.Detail);
        _registerShown = true;
        ApplyDisplayMode();
        RefreshSummary();
    }

    private void ApplyDisplayMode()
    {
        var subject = _subjects.SelectedItem?.ToString() ?? "";
        var display = string.IsNullOrWhiteSpace(subject) ? NoticeDisplay.Idle : NoticeValidation.DisplayFor(subject);
        var studentOn = CurrentStudent() is not null;
        _dateOccurence.Visible = display.Date && display.DateKind == "Occurence";
        _dateLate.Visible = display.Date && display.DateKind == "Late";
        _dateEarly.Visible = display.Date && display.DateKind == "Early";
        _dateCommencement.Visible = display.Date && display.DateKind == "Commencement";
        _date.Visible = display.Date;
        _timeLabel.Visible = _time.Visible = display.Time;
        _timeHint.Visible = display.TimeHint;
        _attLabel.Visible = _att.Visible = display.Attendance;
        _engLabel.Visible = _eng.Visible = display.Engagement;
        _progLabel.Visible = _prog.Visible = display.Progression;
        _unitLabel.Visible = _unit.Visible = display.Unit;
        _passLabel.Visible = _pass.Visible = display.Competent;
        _notesLabel.Visible = _notes.Visible = display.Notes;
        var blockOn = _blocks.SelectedIndex >= 0 && _blocks.SelectedItem is not null;
        var ready = NoticeValidation.HasRequiredInputs(subject, BuildInput(), blockOn, studentOn);
        _submit.Visible = display.Submit && ready;
        RefreshEmailDeliveryIndicator();
        _investigation.Visible = display.Investigation && ready;
        _preview.Visible = false;
        var counters = display.Counters && studentOn;
        _lateLine.Visible = _lateCount.Visible = _lateTimes.Visible = counters;
        _earlyLine.Visible = _earlyCount.Visible = _earlyTimes.Visible = counters;
        _absentLine.Visible = _absentCount.Visible = _absentTimes.Visible = counters;
        _lateRegister.Visible = _absentRegister.Visible = counters && _registerShown;
        // Student Units and Student Re-allocation request stay visible for every
        // subject; they only need a student selected to be usable.
        UpdateCheckUnitsVisible(studentOn);
        _amendExemplar.Visible = studentOn;
    }

    /// <summary>14 Dec 2026: every change to Check Students Units' visibility goes through here (and TeacherHomeActions.ShowStudentUnits). The permission
    /// "Can edit student units" (Owner and Managers always, anyone else when ticked in Edit user) is asked of the Hub live through the host callback.</summary>
    private bool CanEditUnits { get { try { return _session.Host.CanEditStudentUnits(); } catch { return false; } } }

    /// <summary>The Hub says the person's role or ticks changed: show or hide Check Students Units again (the alert row keeps its layout either way).</summary>
    private void OnAccessChanged()
    {
        if (IsDisposed) return;
        if (InvokeRequired) { BeginInvoke(new Action(OnAccessChanged)); return; }
        UpdateCheckUnitsVisible(CurrentStudent() is not null);
        if (_fitBase is not null && !_arrangingFit) ArrangeFullWidth();
    }
    private void UpdateCheckUnitsVisible(bool studentOn) => _checkUnits.Visible = TeacherHomeActions.ShowStudentUnits(studentOn, CanEditUnits, _formerStudent is not null);

    public void RefreshEmailDeliveryIndicator()
    {
        _session.ReloadInstallSettings();
        _autoSend.Visible = _session.Install.SendAutomatically;
        if (_autoSend.Visible)
            _autoSend.BringToFront();
    }

    private void ShowTeacherEmail()
    {
        var name = _teachers.SelectedItem?.ToString();
        var row = _teacherRows.FirstOrDefault(t => t.Name == name);
        _teacherEmail.Text = string.IsNullOrWhiteSpace(row.Email) ? "" : row.Email;
    }


    private NoticeInput BuildInput()
    {
        var unitCode = _unit.Tag as string ?? "";
        var unitTitle = _unit.AccessibleDescription ?? "";
        if (_unit.Visible && _unit.SelectedItem is string item)
        {
            var parts = item.Split(new[] { " - " }, 2, StringSplitOptions.None);
            unitCode = parts[0].Trim();
            unitTitle = parts.Length > 1 ? parts[1].Trim() : "";
        }
        return new NoticeInput
        {
            Subject = _subjects.SelectedItem?.ToString() ?? _subjects.Text,
            TeacherName = _teachers.SelectedItem?.ToString() ?? _teachers.Text,
            TeacherEmail = _teacherEmail.Text,
            ReportingDateText = _date.Visible ? _date.Text : "",
            ReportingTimeText = _time.Text,
            AttendancePunctuality = _att.Text,
            ClassroomEngagement = _eng.Text,
            CourseProgression = _prog.Text,
            UnitCode = unitCode,
            UnitTitle = unitTitle,
            CompetentStatus = _pass.Text,
            Notes = _notes.Text,
            VersionText = AppVersion.Current
        };
    }

    private async Task SubmitAsync(bool previewOnly)
    {
        var recipients = StudentSelection.Recipients(_pick.Recipients);
        if (recipients.Count == 0)
        {
            MessageBox.Show(this, "Please select a student first.", "Notice", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var profiles = new List<StudentProfile>();
        foreach (var item in recipients)
        {
            var profile = _roster.GetProfile(item.StudentId);
            if (profile is null)
            {
                MessageBox.Show(this, "That student was not found in the roster: " + item.DisplayText, "Notice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            profiles.Add(profile);
        }

        var plan = RecipientEmploymentSkip.Plan(profiles);
        if (plan.Skipped.Count > 0)
        {
            MessageBox.Show(this, RecipientEmploymentSkip.AcknowledgementText(plan), "Notice", MessageBoxButtons.OK, MessageBoxIcon.Information);
            if (plan.Send.Count == 0)
                return;
            profiles = plan.Send.ToList();
        }

        // 4.0.0 (Frank 6 Dec 12:11pm): Profiling Correspondence to the ticked students, each with their own units list.
        if (ProfilingCorrespondenceBulk.IsProfilingSubject(_subjects.SelectedItem?.ToString()))
        {
            await SubmitProfilingCorrespondenceAsync(profiles, previewOnly);
            return;
        }

        // 4.0.0 (approved 7:45pm): the Exemplar Profiling Outstanding Alert leaves out students whose profiling exception is in force.
        if (string.Equals(_subjects.SelectedItem?.ToString()?.Trim(), ProfilingCorrespondence.OutstandingAlertSubject, StringComparison.OrdinalIgnoreCase))
        {
            var excepted = profiles.Count(p => ProfilingExceptions.IsExcepted(_attentionInForce, p.StudentId));
            if (excepted > 0)
            {
                profiles = profiles.Where(p => !ProfilingExceptions.IsExcepted(_attentionInForce, p.StudentId)).ToList();
                MessageBox.Show(this, ExceptedLeftOutText(excepted) + (profiles.Count == 0 ? " No email was made." : ""), "Notice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                if (profiles.Count == 0) return;
            }
        }

        var input = BuildInput();
        if (NoticeValidation.IsTermOrYearly(input.Subject) && input.Subject == "Yearly Student Report")
        {
            var days = PromptText("Total School Days", "Please input the total days of school for the year:");
            if (!string.IsNullOrWhiteSpace(days) && int.TryParse(days.Trim(), out _))
                input.TotalSchoolDays = days.Trim();
            else
                MessageBox.Show(this, "Invalid input or cancellation. Please input a valid numeric value for total school days.", "Total School Days", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        var lastDates = new Dictionary<string, DateTime?>(StringComparer.OrdinalIgnoreCase);
        foreach (var profile in profiles)
        {
            var lastDate = profile.LastStudentReportDate;
            if (NoticeValidation.IsTermOrYearly(input.Subject) && lastDate is null)
            {
                var picked = await AskLastReportDateAsync(profile.StudentId);
                if (picked is null) return;
                lastDate = picked;
            }
            lastDates[profile.StudentId] = lastDate;
        }

        var body = await EmailDirectory.LoadTemplateBodyAsync(_session.Store, input.Subject);
        if (string.IsNullOrWhiteSpace(body) && !previewOnly)
        {
            var go = MessageBox.Show(
                this,
                "There is no HTML body stored for this subject yet. An Outlook draft can still be opened with an empty body so you can type it. Continue?",
                "Email template",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);
            if (go != DialogResult.Yes) return;
        }

        var addresses = await EmailDirectory.LoadAddressesAsync(_session.Store);
        var templateCc = await EmailDirectory.LoadTemplateCcAsync(_session.Store, input.Subject);
        var signature = await EmailSignature.LoadChoiceAsync(_session.Store, _session.Settings, AppVersion.Current);
        var unitsHtml = await LoadUnitsRequiringImprovementHtmlAsync(profiles, input.Subject, body);
        var batch = NoticeBatch.ComposeEach(
            profiles, input, body, addresses, signature,
            profile => lastDates.TryGetValue(profile.StudentId, out var date) ? date : profile.LastStudentReportDate,
            templateCc,
            profile => unitsHtml.TryGetValue(profile.StudentId, out var html) ? html : null);
        var failures = NoticeBatch.Failures(batch);
        if (failures.Count > 0)
        {
            MessageBox.Show(this, NoticeBatch.FormatFailures(failures), "Notice", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        if (previewOnly)
        {
            ShowHtmlPreview(batch[0].Compose.HtmlBody, input.Subject);
            return;
        }

        var drafts = batch.Select(item => item.Compose.Draft!).ToList();
        var install = _session.Install;
        if (MailDispatch.ShouldConfirmBulk(install, drafts.Count))
        {
            var go = MessageBox.Show(this, MailDispatch.BulkConfirmText(drafts.Count), "Notice", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (go != DialogResult.Yes) return;
        }

        var delivered = MailDispatch.DeliverAll(_mail, drafts, install, _session.IsTestMode);
        var anyOpened = false;
        for (var i = 0; i < batch.Count; i++)
        {
            var outcome = i < delivered.Items.Count ? delivered.Items[i].Outcome : MailDispatchOutcome.Failed;
            if (outcome == MailDispatchOutcome.Failed) continue;
            anyOpened = true;
            await StudentLogsSideEffects.ApplyAsync(_session.Store, batch[i].Student.StudentId, batch[i].Compose.SideEffect);
        }
        if (!anyOpened)
        {
            MessageBox.Show(this, delivered.SummaryText(), "Outlook", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        await _roster.ReloadAsync();
        ShowSelectedStudent();
        ClearNoticeFields();
        var done = install.SendAutomatically
            ? delivered.SummaryText()
            : (batch.Count == 1 ? "Your Email has been Generated!" : "Your Emails have been Generated!");
        TrainingHooks.Fire(TrainingHook.SrEmployerSubmit);   // 3.0.0 item 14
        MessageBox.Show(this, done, "Notice", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private async Task InvestigationAsync()
    {
        var item = CurrentStudent();
        if (item is null)
        {
            MessageBox.Show(this, "Please select a student first.", "Student Investigation", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var emailed = MessageBox.Show(this, "Has the student been emailed?", "Emailed Student?", MessageBoxButtons.YesNo) == DialogResult.Yes ? "Yes" : "No";
        var rang = MessageBox.Show(this, "Have you Rang the student?", "Rang Student?", MessageBoxButtons.YesNo) == DialogResult.Yes ? "Yes" : "No";
        var otherYes = MessageBox.Show(this, "Has any other form of contact been made?", "Other Contact?", MessageBoxButtons.YesNo) == DialogResult.Yes;
        var other = otherYes ? "Yes" : "No";
        var otherText = "";
        if (otherYes)
            otherText = PromptText("What type of contact was made?", "What type of contact was made?") ?? "";

        await StudentLogsSideEffects.WriteInvestigationFieldsAsync(_session.Store, item.StudentId, emailed, rang, other, otherText);
        MessageBox.Show(this, "Responses written successfully.", "Student Investigation", MessageBoxButtons.OK, MessageBoxIcon.Information);

        var input = BuildInput();
        input.Subject = "Student Investigation";
        if (_subjects.Items.Contains("Student Investigation"))
            _subjects.SelectedItem = "Student Investigation";
        input.EmailedStudent = emailed;
        input.RangStudent = rang;
        input.OtherContact = other;
        input.OtherContactText = otherText;
        await SubmitInvestigationDraftAsync(item.StudentId, input);
    }

    private async Task SubmitInvestigationDraftAsync(string studentId, NoticeInput input)
    {
        var profile = _roster.GetProfile(studentId);
        if (profile is null) return;
        var plan = RecipientEmploymentSkip.Plan(new[] { profile });
        if (plan.Skipped.Count > 0)
        {
            MessageBox.Show(this, RecipientEmploymentSkip.AcknowledgementText(plan), "Notice", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        var body = await EmailDirectory.LoadTemplateBodyAsync(_session.Store, "Student Investigation");
        var addresses = await EmailDirectory.LoadAddressesAsync(_session.Store);
        var templateCc = await EmailDirectory.LoadTemplateCcAsync(_session.Store, "Student Investigation");
        var signature = await EmailSignature.LoadChoiceAsync(_session.Store, _session.Settings, AppVersion.Current);
        var composed = EmailComposer.Compose(profile, input, body, addresses, signature, profile.LastStudentReportDate, templateCc);
        if (!composed.Succeeded)
        {
            MessageBox.Show(this, composed.Message, "Student Investigation", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        var delivered = MailDispatch.DeliverOne(_mail, composed.Draft!, _session.Install, _session.IsTestMode);
        if (delivered.Outcome == MailDispatchOutcome.Failed)
        {
            MessageBox.Show(this, delivered.Error ?? "The email could not be sent or opened as a draft.", "Outlook", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        var done = delivered.Outcome == MailDispatchOutcome.Sent
            ? "Sent 1 email."
            : delivered.Outcome == MailDispatchOutcome.FailedThenDisplayed
                ? "The email could not be sent and was opened as a draft instead."
                : "Your Email has been Generated!";
        MessageBox.Show(this, done, "Notice", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }


    /// <summary>
    /// Shared Units requiring improvement list for the Exemplar Profiling Outstanding Alert (and any
    /// template that uses the same submit-cards / Energy Safe Victoria wording). Same builder as Email
    /// Profiling Correspondence. A load failure leaves the section out so the rest of the email still goes.
    /// </summary>
    private async Task<Dictionary<string, string>> LoadUnitsRequiringImprovementHtmlAsync(
        IReadOnlyList<StudentProfile> profiles, string? subject, string? templateBody)
    {
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var needed = string.Equals(subject?.Trim(), ProfilingCorrespondence.OutstandingAlertSubject, StringComparison.OrdinalIgnoreCase)
                     || (templateBody ?? "").IndexOf(ProfilingCorrespondence.SubmitCardsLandmark, StringComparison.OrdinalIgnoreCase) >= 0;
        if (!needed) return map;
        foreach (var profile in profiles)
        {
            // 13 Dec 2026: the shared helper, also used by Training Contract Completion – Incomplete Profiling
            var html = await StudentReportingHost.UnitsRequiringImprovementHtmlAsync(_session, profile);
            if (html.Length > 0) map[profile.StudentId] = html;
        }
        return map;
    }

    private async Task ShowHelpAsync()
    {
        var subject = _subjects.SelectedItem?.ToString();
        if (string.IsNullOrWhiteSpace(subject))
        {
            MessageBox.Show(this, "Select an email subject first.", "Help", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        var help = await EmailDirectory.LoadTemplateHelpAsync(_session.Store, subject);
        MessageBox.Show(this, string.IsNullOrWhiteSpace(help) ? "No help text is stored for this subject yet." : help, subject, MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    // Sweep 15 Nov 2026: saved with await (it used .GetAwaiter().GetResult() on the screen thread, which blocks and can deadlock on SharePoint).
    private async Task<DateTime?> AskLastReportDateAsync(string studentId)
    {
        using var form = new Form
        {
            Text = "Last report date",
            AutoScaleMode = AutoScaleMode.None,
            StartPosition = FormStartPosition.CenterParent,
            ClientSize = new Size(480, 220),
            MinimumSize = new Size(420, 200),
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false,
            MinimizeBox = false
        };
        UiTheme.ApplyFormDefaults(form);
        var label = new Label
        {
            Dock = DockStyle.Top,
            Height = 116,
            Padding = new Padding(12),
            Text = "It seems this student has never had a previous Student Report before,\nPlease Select the Date When this log started.\n(This is usually the start of a term date and/or the first date of class the student was enrolled in)\nThis only needs to be set once."
        };
        var picker = new DateTimePicker { Format = DateTimePickerFormat.Long, Width = 240, Value = DateTime.Today, Location = new Point(12, 124) };
        var ok = UiTheme.PrimaryButton("OK");
        ok.Location = new Point(270, 122);
        ok.DialogResult = DialogResult.OK;
        form.Controls.Add(ok);
        form.Controls.Add(picker);
        form.Controls.Add(label);
        form.AcceptButton = ok;
        SrDpi.Manage(form);   // 4.0.0 (6 Dec 9:21am): scaled with the screen by SrDpi
        if (form.ShowDialog(this) != DialogResult.OK) return null;
        await StudentLogsSideEffects.SetLastReportDateAsync(_session.Store, studentId, picker.Value);
        return picker.Value.Date;
    }

    private void ClearNoticeFields()
    {
        _subjects.SelectedIndex = -1;
        _teachers.SelectedIndex = -1;
        _teacherEmail.Text = "";
        _date.Value = DateTime.Today;
        _time.Text = "";
        _att.SelectedIndex = -1;
        _eng.SelectedIndex = -1;
        _prog.SelectedIndex = -1;
        _unit.SelectedIndex = -1;
        _pass.SelectedIndex = -1;
        _notes.Text = "";
        ApplyDisplayMode();
    }

    private static void ShowHtmlPreview(string html, string title)
    {
        using var form = new Form
        {
            Text = "Preview email — " + title,
            AutoScaleMode = AutoScaleMode.None,
            StartPosition = FormStartPosition.CenterParent,
            ClientSize = new Size(720, 520),
            MinimumSize = new Size(480, 320)
        };
        UiTheme.ApplyFormDefaults(form);
        var browser = new WebBrowser { Dock = DockStyle.Fill, ScriptErrorsSuppressed = true, DocumentText = html ?? "" };
        form.Controls.Add(browser);
        SrDpi.Manage(form);   // 4.0.0 (6 Dec 9:21am): scaled with the screen by SrDpi
        form.ShowDialog();
    }

    private string? PromptText(string title, string message)
    {
        using var form = new Form
        {
            Text = title,
            AutoScaleMode = AutoScaleMode.None,
            StartPosition = FormStartPosition.CenterParent,
            ClientSize = new Size(400, 160),
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false,
            MinimizeBox = false
        };
        UiTheme.ApplyFormDefaults(form);
        var label = new Label { Text = message, AutoSize = true, MaximumSize = new Size(360, 0), Location = new Point(16, 16) };
        var box = new TextBox { Width = 320, Location = new Point(16, 70), BorderStyle = BorderStyle.FixedSingle };
        var ok = UiTheme.PrimaryButton("OK");
        ok.Location = new Point(150, 110);
        ok.DialogResult = DialogResult.OK;
        form.Controls.Add(label);
        form.Controls.Add(box);
        form.Controls.Add(ok);
        form.AcceptButton = ok;
        SrDpi.Manage(form);   // 4.0.0 (6 Dec 9:21am): scaled with the screen by SrDpi
        return form.ShowDialog(this) == DialogResult.OK ? box.Text : null;
    }

    private static ComboBox Combo(params string[] items)
    {
        var box = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 200 };
        box.Items.AddRange(items);
        return box;
    }

    private static Label LabelOf(string text) => new()
    {
        Text = text,
        AutoSize = true,
        Padding = new Padding(0, 6, 6, 0)
    };
}
