using System.Drawing;
using System.Reflection;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

public sealed partial class TeacherHomePanel
{
    internal const int FormWidth = 1409;
    internal const int FormHeight = 1047;   // 14 Dec 2026 (Mockup A): 28 more so the rows start under a header that wraps to two lines
    /// <summary>14 Dec 2026 (Frank, Mockup A approved "Build Mockup A"): the page fills the Hub page width. FormWidth is its minimum. Every
    /// existing control sits in the left column (LeftColumnWidth at 100%), the read-only Student units and profiling, Why the profiling alert
    /// shows and Attendance and cards boxes fill the right column, and the top rows and the yellow Selected Student box run full width.</summary>
    internal const int LeftColumnLeft = 8, LeftColumnWidth = 880, ColumnGap = 12, PageMargin = 8, AlertRowGap = 8;
    internal const int SummaryLeft = LeftColumnLeft + LeftColumnWidth + ColumnGap;
    /// <summary>At the minimum width: Check Students Units and Amend/Assign end the student row, the logo the top row. Wider pages move them right.</summary>
    internal const int LogoBoxLeft = FormWidth - PageMargin - StudentUnitsHeader.BoxWidth, LogoBoxTop = 4;
    private int _logoDesignX = LogoBoxLeft;

    private readonly PictureBox _logo = new() { SizeMode = PictureBoxSizeMode.Zoom };
    private readonly Label _title = new();
    private readonly Label _version = new();
    private readonly Label _copyright = new();
    private readonly Button _ul = new();
    private readonly Label _connectionStatus = new();
    private readonly Button _reconnect = new();
    private readonly Label _dbCurrentLabel = new();
    private readonly Label _dbDate = new();
    private readonly FlowLayoutPanel _dbCurrent = new();
    private readonly FlowLayoutPanel _profiling = new();
    private readonly Button _exit = new();
    private readonly Label _searchLabel = new();
    private readonly Button _searchBtn = new();
    private readonly Label _orLabel = new();
    private readonly Label _blockLabel = new();
    private readonly Label _selectStudentLabel = new();
    private readonly GroupBox _selectedGroup = new();
    private readonly Label _selectedStudent = new();
    private readonly Label _emailSubjectLabel = new();
    private readonly Label _teacherNameLabel = new();
    private readonly Label _lateLine = new();
    private readonly Label _lateCount = new();
    private readonly Label _lateTimes = new();
    private readonly Label _earlyLine = new();
    private readonly Label _earlyCount = new();
    private readonly Label _earlyTimes = new();
    private readonly Label _absentLine = new();
    private readonly Label _absentCount = new();
    private readonly Label _absentTimes = new();
    // 6.0.0 EHA-125: the counts from the attendance register marks, beside the notice counts (which are kept)
    private readonly Label _lateRegister = new();
    private readonly Label _absentRegister = new();
    private readonly ToolTip _registerTip = new();
    private readonly Label _dateOccurence = new();
    private readonly Label _dateLate = new();
    private readonly Label _dateEarly = new();
    private readonly Label _dateCommencement = new();
    private readonly Label _timeHint = new();
    private readonly Label _separator = new();
    private readonly Label _investigationBanner = new();
    private readonly Label _profilingApiLabel = new();
    private readonly Label _profilingAlert = new();
    private readonly Label _cardsOutstandingLabel = new();
    private readonly Label _cardsOutstandingValue = new();
    private readonly Label _cardsNotVerifiedLabel = new();
    private readonly Label _cardsNotVerifiedValue = new();
    private readonly Label _cardsEmployerVerifiedLabel = new();
    private readonly Label _cardsEmployerVerifiedValue = new();
    private readonly Label _lastCardLabel = new();
    private readonly Label _lastCardValue = new();
    private Action? _openSettings;
    private Action? _showOwner;

    internal void BindShellActions(Action openSettings, Action showOwner, string? stripText = null)
    {
        _openSettings = openSettings;
        _showOwner = showOwner;
    }

    /// <summary>Updates the top-left SharePoint badge. Location, font and size are left unchanged.</summary>
    internal void SetSharePointConnectionStatus(string text, Color color)
    {
        _connectionStatus.Text = text;
        _connectionStatus.ForeColor = color;
        _connectionStatus.AutoSize = true;
    }

    internal void BindRetry(Func<Task> retry)
    {
        _reconnect.Text = SharePointConnectionStatus.Retry;
        _reconnect.Visible = true;
        _reconnect.Click += async (_, _) =>
        {
            _reconnect.Enabled = false;
            try { await retry(); }
            finally { _reconnect.Enabled = true; }
        };
    }

    /// <summary>4.0.0 (Frank 23 Nov 3:10pm and 3:35pm): no Settings or Owner/Admin password. Import StudentOne Reports is shown only to people
    /// with the "Can import StudentOne reports" tick (the Owner and Managers always). Settings moved to the Hub's Settings, Student reporting.</summary>
    private void OnUlClicked()
    {
        if (!SafeCanImport()) return;
        _showOwner?.Invoke();
    }

    internal bool SafeCanImport() { try { return _session.Host.CanImportReports(); } catch { return false; } }

    /// <summary>Shows or hides Import StudentOne Reports (read each time the page refreshes, so a tick change applies straight away).</summary>
    internal void RefreshImportAccess() => _ul.Visible = SafeCanImport();

    /// <summary>4.0.0: how far the page moves up once the logo, title, version and copyright are gone.</summary>
    internal const int HubShift = 100;

    /// <summary>4.0.0 (Frank 23 Nov 2:40pm, mockups 01 to 04 approved 2:52pm): no logo, title, version, copyright or Exit inside the Hub,
    /// everything below the old title band moves up, and the Hub colours and flat buttons are used.</summary>
    private void ApplyHubLook()
    {
        foreach (var c in new Control[] { _title, _version, _copyright, _exit }) { c.Visible = false; Controls.Remove(c); }
        foreach (Control c in Controls)
            if (c.Top >= 120 && c.Name is not ("TeacherHomeHeader" or "TeacherHomeProfiling")) c.Top -= HubShift;
        Height -= HubShift;
        MinimumSize = new Size(MinimumSize.Width, Math.Max(0, MinimumSize.Height - HubShift));
        UiTheme.HubRestyle(this, _submit);
    }

    private void BuildV32Layout()
    {
        AutoScroll = false;
        Dock = DockStyle.None;
        Size = new Size(FormWidth, FormHeight);
        MinimumSize = new Size(FormWidth, FormHeight);
        BackColor = SystemColors.GradientActiveCaption;
        Font = new Font("Segoe UI", 12F);
        Padding = Padding.Empty;
        AutoScaleMode = AutoScaleMode.None;

        _logo.Name = "TeacherHomeLogo";
        ApplyLogo();   // 4.0.0 (mockup sr-main-logo-label.png approved 29 Nov 2026): the Branding logo top left, fitted inside 170 x 62
        VuArtwork.Changed += (_, _) =>
        {
            if (IsHandleCreated && !IsDisposed) BeginInvoke(ApplyLogo);
        };

        _title.Text = "Student Employer Reporting";
        _title.Font = new Font("Segoe UI", 24F);
        _title.AutoSize = true;
        _title.Location = new Point(598, 30);

        _version.Text = AppVersion.Current;
        _version.TextAlign = ContentAlignment.MiddleCenter;
        _version.AutoSize = true;
        _version.Location = new Point(598, 73);
        _version.MinimumSize = new Size(407, 0);

        _copyright.Text = "Copyright © " + DateTime.Today.Year + " by Frank Offer";
        _copyright.AutoSize = true;
        _copyright.Location = new Point(696, 94);

        Standard(_ul);
        _ul.Text = "Import StudentOne Reports";
        _ul.Name = "ImportStudentOneReports";
        _ul.Visible = SafeCanImport();
        _ul.Font = new Font("Segoe UI", 9.75F);
        _ul.AutoSize = true;
        _ul.MinimumSize = new Size(90, 31);
        _ul.Click += (_, _) => OnUlClicked();

        _connectionStatus.Font = new Font("Segoe UI", 9.75F);
        _connectionStatus.Text = SharePointConnectionStatus.Checking(_session.Host.SqlServer);
        _connectionStatus.ForeColor = Color.DimGray;
        _connectionStatus.AutoSize = true;
        _connectionStatus.Margin = new Padding(8, 6, 8, 0);
        // Stay in the left of the title (x=598) so a long reason wraps instead of covering the heading.
        _connectionStatus.MaximumSize = new Size(360, 0);

        Standard(_reconnect);
        _reconnect.Text = SharePointConnectionStatus.Retry;
        _reconnect.AutoSize = true;
        _reconnect.MinimumSize = new Size(80, 31);
        _reconnect.Visible = true;

        _dbCurrentLabel.Text = "Student Database Current as of:";
        _dbCurrentLabel.Font = new Font("Segoe UI", 9.75F);
        _dbCurrentLabel.AutoSize = true;
        _dbCurrentLabel.Margin = new Padding(0, 6, 4, 0);
        _dbDate.Font = new Font("Segoe UI", 9.75F);
        _dbDate.AutoSize = true;
        _dbDate.Margin = new Padding(0, 6, 0, 0);
        _dbDate.Text = "";
        // Keep the label and the date as one unit so 17/11/2026 cannot wrap onto the next line on its own
        // at 100%, 125% or 150% scaling.
        _dbCurrent.Name = "TeacherHomeDatabaseDate";
        _dbCurrent.AutoSize = true;
        _dbCurrent.AutoSizeMode = AutoSizeMode.GrowAndShrink;
        _dbCurrent.WrapContents = false;
        _dbCurrent.Margin = new Padding(12, 2, 8, 0);
        _dbCurrent.Padding = Padding.Empty;
        _dbCurrent.Visible = false;
        _dbCurrent.Controls.Add(_dbCurrentLabel);
        _dbCurrent.Controls.Add(_dbDate);

        // Flow layout so Settings, the status, Retry and the date never overlap at 100%, 125% or 150% scaling.
        var header = new FlowLayoutPanel
        {
            Name = "TeacherHomeHeader",
            Location = new Point(4, 4),
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = true,
            MaximumSize = new Size(860, 0),   // 14 Dec 2026 (Mockup A): one row across the top
            Margin = Padding.Empty,
            Padding = Padding.Empty,
            BackColor = Color.Transparent,
            TabIndex = 0
        };
        header.Controls.Add(_ul);
        header.Controls.Add(_connectionStatus);
        header.Controls.Add(_reconnect);
        header.Controls.Add(_dbCurrent);
        Controls.Add(header);



        Standard(_exit);
        _exit.Text = "Exit";
        Place(_exit, 1227, 88, 170, 50);
        _exit.Click += (_, _) => FindForm()?.Close();

        _profilingApiLabel.Text = "Profiling API:";
        _profilingApiLabel.Font = new Font("Segoe UI", 9.75F);
        _profilingApiLabel.AutoSize = true;
        _profilingApiLabel.Margin = new Padding(0, 0, 4, 0);
        _profilingApiLabel.Visible = false;

        _profilingStatus.AutoSize = true;
        _profilingStatus.Font = new Font("Segoe UI", 9.75F);
        // Stay in the gutter left of the logo (x=147, width 130) so Profiling API: Connected stays
        // aligned and is not clipped at 100%, 125% or 150% scaling. AutoSize with no padding was a
        // few pixels too short, so the bottom of "Connected" was chopped.
        _profilingStatus.MaximumSize = new Size(240, 0);
        _profilingStatus.Padding = new Padding(0, 2, 0, 6);
        _profilingStatus.MinimumSize = new Size(0, _profilingStatus.Font.Height + 8);
        _profilingStatus.Margin = Padding.Empty;
        _profilingStatus.Visible = false;

        _profiling.Name = "TeacherHomeProfiling";
        _profiling.Location = new Point(870, 10);   // 14 Dec 2026 (Mockup A): beside the header row, left of the logo
        _profiling.AutoSize = true;
        _profiling.AutoSizeMode = AutoSizeMode.GrowAndShrink;
        _profiling.WrapContents = true;
        _profiling.MaximumSize = new Size(340, 0);
        _profiling.Margin = Padding.Empty;
        _profiling.Padding = Padding.Empty;
        _profiling.BackColor = Color.Transparent;
        _profiling.Controls.Add(_profilingApiLabel);
        _profiling.Controls.Add(_profilingStatus);

        _searchLabel.Text = "Search student:";
        _searchLabel.AutoSize = true;
        _searchLabel.Location = new Point(8, 178);
        Place(_search, 128, 174, 260, 29);   // 14 Dec 2026 (Mockup A): one Search student box, wider for names and emails
        _search.Font = Font;
        Standard(_searchBtn);
        _searchBtn.Text = "Search";
        Place(_searchBtn, 394, 174, 100, 29);
        _searchBtn.Click += (_, _) => RunSearch();
        _search.KeyDown += (_, e) => OnSearchKeyDown(e);
        _search.TextChanged += (_, _) => OnSearchTextChanged();
        _search.LostFocus += (_, _) => OnSearchLostFocus();

        _orLabel.Text = "or";
        _orLabel.AutoSize = true;
        _orLabel.Location = new Point(506, 178);

        _blockLabel.Text = "Select BlockGroup/Class Name:";
        _blockLabel.Font = new Font("Segoe UI", 12F);
        _blockLabel.AutoSize = true;
        _blockLabel.Location = new Point(531, 178);
        Place(_blocks, 759, 174, 279, 29);
        _blocks.Font = Font;

        // 9.75F is about 17 pixels tall, so at (652, 225) the label sits above the list at y=250
        // with a clear gap at 100%, 125% and 150% scaling (SrDpi scales both).
        _selectStudentLabel.Text = "Select a student from list:";
        _selectStudentLabel.Font = new Font("Segoe UI", 9.75F);
        _selectStudentLabel.AutoSize = true;
        _selectStudentLabel.Location = new Point(8, 218);
        _selectStudentLabel.Visible = false;

        Standard(_checkUnits);
        _checkUnits.Text = "Check Students Units";
        Place(_checkUnits, 975, 212, 170, 29);   // 14 Dec 2026 (Frank): moved to the far right of the alert row by InitEmployerPanel (the row between the yellow box and the employer panel)
        _checkUnits.Visible = false;

        Standard(_amendExemplar);
        _amendExemplar.Text = "Amend/Assign Exemplar profiling email";
        _amendExemplar.Font = new Font("Segoe UI", 9F);
        Place(_amendExemplar, 1151, 212, 250, 29);   // 14 Dec 2026 (Frank): moved to the far left of the alert row by InitEmployerPanel
        _amendExemplar.Visible = false;

        Place(_students, 175, 212, 732, 29);
        _students.Font = Font;
        _students.Visible = false;

        _unemployedWarning.Font = new Font("Segoe UI", 8.25F, FontStyle.Bold);
        _unemployedWarning.ForeColor = Color.Red;
        _unemployedWarning.AutoSize = false;
        _unemployedWarning.MaximumSize = Size.Empty;
        Place(_unemployedWarning, 175, 242, 900, 17);
        _unemployedWarning.Visible = false;

        _selectedGroup.Text = "Selected Student";
        _selectedGroup.BackColor = Color.FromArgb(255, 255, 192);
        Place(_selectedGroup, 8, 261, 1393, 64);   // 14 Dec 2026 (Mockup A): full width (wider windows: ArrangeFullWidth)
        _selectedGroup.Visible = false;

        _selectedStudent.BackColor = Color.FromArgb(255, 255, 192);
        _selectedStudent.ForeColor = Color.Red;
        _selectedStudent.Font = new Font("Segoe UI", 14.25F);
        _selectedStudent.TextAlign = ContentAlignment.MiddleCenter;
        _selectedStudent.AutoSize = false;
        _selectedStudent.Size = new Size(1377, 34);
        _selectedStudent.Location = new Point(8, 26);
        _selectedStudent.Visible = true;
        _selectedGroup.Controls.Add(_selectedStudent);
        _selectedStudent.BringToFront();

        _profilingAlert.Text = "EXEMPLAR PROFILING ALERT!";
        _profilingAlert.Font = new Font("Segoe UI", 15.75F, FontStyle.Bold);
        _profilingAlert.ForeColor = Color.Red;
        _profilingAlert.AutoSize = false;
        _profilingAlert.TextAlign = ContentAlignment.MiddleCenter;   // 14 Dec 2026 (Mockup A): centred over the left column
        Place(_profilingAlert, 8, 290, 880, 30);   // LeftColumnWidth x AlertRowHeight   // placed on its own row above the employer panel by InitEmployerPanel
        _profilingAlert.Visible = false;

        _investigationBanner.Text = "Student Under Investigation";
        _investigationBanner.Font = new Font("Segoe UI", 14.25F, FontStyle.Bold);
        _investigationBanner.ForeColor = Color.Red;
        _investigationBanner.TextAlign = ContentAlignment.MiddleCenter;
        Place(_investigationBanner, 10, 290, 342, 29);   // placed in the alert row by InitEmployerPanel (not shown since V3.2)
        _investigationBanner.Visible = false;

        Place(_subjects, 120, 329, 330, 29);
        _subjects.Font = Font;
        _subjects.Visible = false;
        Standard(_help);
        _help.Text = "?";
        Place(_help, 456, 329, 36, 29);
        _help.Visible = false;
        Place(_teachers, 578, 329, 302, 29);
        _teachers.Font = Font;
        _teachers.Visible = false;
        _emailSubjectLabel.Text = "Email Subject:";
        _emailSubjectLabel.Font = new Font("Segoe UI", 12F);
        _emailSubjectLabel.AutoSize = true;
        _emailSubjectLabel.Location = new Point(8, 333);
        _emailSubjectLabel.Visible = false;
        _teacherNameLabel.Text = "Teacher:";
        _teacherNameLabel.Font = new Font("Segoe UI", 12F);
        _teacherNameLabel.AutoSize = true;
        _teacherNameLabel.Location = new Point(506, 333);
        _teacherNameLabel.Visible = false;

        _teacherEmail.AutoSize = true;
        _teacherEmail.Location = new Point(584, 362);
        _teacherEmail.Visible = false;
        _teacherEmail.Padding = Padding.Empty;

        _incorrectEmployment.Font = new Font("Segoe UI", 8.25F);
        _incorrectEmployment.AutoSize = true;
        _incorrectEmployment.Location = new Point(147, 455);
        _incorrectEmployment.Visible = false;
        _notEmployed.Font = new Font("Segoe UI", 8.25F);
        _notEmployed.AutoSize = true;
        _notEmployed.Location = new Point(355, 455);
        _notEmployed.Visible = false;

        _resit.ForeColor = Color.Fuchsia;
        _resit.Font = Font;
        _resit.TextAlign = ContentAlignment.MiddleCenter;
        _resit.AutoSize = false;
        _resit.MaximumSize = Size.Empty;
        Place(_resit, 8, 362, 568, 20);

        _unemployedSince.Font = new Font("Segoe UI", 8.25F);
        _unemployedSince.ForeColor = Color.DarkRed;
        _unemployedSince.AutoSize = true;
        _unemployedSince.Location = new Point(541, 456);
        _unemployedSince.Padding = Padding.Empty;
        _unemployedSince.Visible = false;

        Place(_date, 222, 388, 345, 29);
        _date.Font = Font;
        _date.Format = DateTimePickerFormat.Long;
        _date.Visible = false;

        _lateTimes.Text = "times since last Student Progress Report";
        _lateTimes.AutoSize = true;
        _lateTimes.Location = new Point(363, 537);
        _lateTimes.Visible = false;
        _lateLine.Text = "Currently this student has been late:";
        // 4.0.0 (mockup sr-main-logo-label.png approved 29 Nov 2026): right-aligned so the text ends 6 px before its count box
        _lateLine.TextAlign = ContentAlignment.MiddleRight;
        Place(_lateLine, 8, 538, 298, 22);
        _lateLine.Visible = false;
        _lateCount.Text = "0";
        _lateCount.TextAlign = ContentAlignment.MiddleCenter;
        Place(_lateCount, 312, 539, 45, 19);   // 19 high: the three rows are 20 and 21 px apart, so no box touches the next
        _lateCount.Visible = false;

        _dateCommencement.Text = "Class Commencement Date:";
        _dateCommencement.Font = new Font("Segoe UI", 12F);
        _dateCommencement.AutoSize = true;
        _dateCommencement.Location = new Point(8, 391);
        _dateCommencement.Visible = false;
        _dateEarly.Text = "Date of Early Departure:";
        _dateEarly.AutoSize = true;
        _dateEarly.Location = new Point(8, 391);
        _dateEarly.Visible = false;
        _dateLate.Text = "Date of Late Arrival:";
        _dateLate.AutoSize = true;
        _dateLate.Location = new Point(8, 391);
        _dateLate.Visible = false;
        _dateOccurence.Text = "Date of Occurence:";
        _dateOccurence.AutoSize = true;
        _dateOccurence.Location = new Point(8, 391);
        _dateOccurence.Visible = false;

        _earlyCount.Text = "0";
        _earlyCount.TextAlign = ContentAlignment.MiddleCenter;
        Place(_earlyCount, 312, 559, 45, 19);   // 19 high: the three rows are 20 and 21 px apart, so no box touches the next
        _earlyCount.Visible = false;
        _earlyTimes.Text = "times since last Student Progress Report";
        _earlyTimes.AutoSize = true;
        _earlyTimes.Location = new Point(363, 559);
        _earlyTimes.Visible = false;
        _earlyLine.Text = "Currently this student as departed early:";
        _earlyLine.TextAlign = ContentAlignment.MiddleRight;
        Place(_earlyLine, 8, 560, 298, 22);
        _earlyLine.Visible = false;

        _unitAlert.Font = new Font("Segoe UI", 18F, FontStyle.Bold);
        _unitAlert.ForeColor = Color.Red;
        _unitAlert.AutoSize = false;
        _unitAlert.MaximumSize = Size.Empty;
        _unitAlert.Padding = Padding.Empty;
        Place(_unitAlert, 585, 388, 295, 66);   // 14 Dec 2026 (Mockup A): right of the date and second field rows, two lines when long

        _absentCount.Text = "0";
        _absentCount.TextAlign = ContentAlignment.MiddleCenter;
        Place(_absentCount, 312, 580, 45, 19);   // 19 high: the three rows are 20 and 21 px apart, so no box touches the next
        _absentCount.Visible = false;
        _absentTimes.Text = "times since last Student Progress Report";
        _absentTimes.AutoSize = true;
        _absentTimes.Location = new Point(363, 580);
        _absentTimes.Visible = false;
        _lateRegister.Text = "Registers: 0";
        _lateRegister.Font = new Font("Segoe UI", 9.75F);
        _lateRegister.ForeColor = Color.FromArgb(0x1F, 0x4E, 0x79);
        _lateRegister.AutoSize = true;
        _lateRegister.Location = new Point(655, 540);
        _lateRegister.Visible = false;
        _absentRegister.Text = "Registers: 0";
        _absentRegister.Font = new Font("Segoe UI", 9.75F);
        _absentRegister.ForeColor = Color.FromArgb(0x1F, 0x4E, 0x79);
        _absentRegister.AutoSize = true;
        _absentRegister.Location = new Point(655, 583);
        _absentRegister.Visible = false;
        _absentLine.Text = "Currently this student has been absent:";
        _absentLine.TextAlign = ContentAlignment.MiddleRight;
        Place(_absentLine, 8, 581, 298, 22);
        _absentLine.Visible = false;

        _separator.Text = "--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------";
        Place(_separator, 8, 603, 872, 17);   // 14 Dec 2026: the dashes end inside the left column
        _separator.Visible = false;

        _cardsOutstandingLabel.Text = "Cards not submitted/Outstanding:";
        _cardsOutstandingLabel.AutoSize = true;
        _cardsOutstandingLabel.ForeColor = Color.Red;
        _cardsOutstandingLabel.Location = new Point(8, 624);
        _cardsOutstandingLabel.Visible = false;
        _cardsOutstandingValue.AutoSize = true;
        _cardsOutstandingValue.Location = new Point(253, 624);
        _cardsOutstandingValue.Text = "?";
        _cardsOutstandingValue.Visible = false;

        _cardsNotVerifiedLabel.Text = "Cards Submitted (Not verified):";
        _cardsNotVerifiedLabel.AutoSize = true;
        _cardsNotVerifiedLabel.ForeColor = Color.Orange;
        _cardsNotVerifiedLabel.Location = new Point(450, 624);
        _cardsNotVerifiedLabel.Visible = false;
        _cardsNotVerifiedValue.AutoSize = true;
        _cardsNotVerifiedValue.Location = new Point(672, 624);
        _cardsNotVerifiedValue.Text = "?";
        _cardsNotVerifiedValue.Visible = false;

        _cardsEmployerVerifiedLabel.Text = "Cards submitted (Employer Verified):";
        _cardsEmployerVerifiedLabel.AutoSize = true;
        _cardsEmployerVerifiedLabel.ForeColor = Color.DarkGreen;
        _cardsEmployerVerifiedLabel.Location = new Point(8, 646);
        _cardsEmployerVerifiedLabel.Visible = false;
        _cardsEmployerVerifiedValue.AutoSize = true;
        _cardsEmployerVerifiedValue.Location = new Point(270, 646);
        _cardsEmployerVerifiedValue.Text = "?";
        _cardsEmployerVerifiedValue.Visible = false;

        _lastCardLabel.Text = "Last Card Submission:";
        _lastCardLabel.AutoSize = true;
        _lastCardLabel.ForeColor = Color.Blue;
        _lastCardLabel.Location = new Point(450, 646);
        _lastCardLabel.Visible = false;
        _lastCardValue.AutoSize = true;
        _lastCardValue.Location = new Point(608, 646);
        _lastCardValue.Text = "?";
        _lastCardValue.Visible = false;

        StyleFieldLabel(_attLabel, "Attendance/Punctuality:", 8, 428);
        Place(_att, 222, 425, 345, 29);
        _att.Font = Font;
        _att.Visible = false;
        StyleFieldLabel(_timeLabel, "Time:", 8, 428);   // 14 Dec 2026: Time, Unit and Passed/Failed Unit never show with the three report fields, so they use those rows
        Place(_time, 222, 425, 149, 29);
        _time.Font = new Font("Segoe UI", 12F);
        _time.TextAlign = HorizontalAlignment.Center;
        _time.Visible = false;
        _timeHint.Text = "HH:MM AM/PM";
        _timeHint.AutoSize = true;
        _timeHint.Location = new Point(377, 428);
        _timeHint.Visible = false;

        StyleFieldLabel(_engLabel, "Class Room Engagement:", 8, 465);
        Place(_eng, 222, 462, 345, 29);
        _eng.Font = Font;
        _eng.Visible = false;
        StyleFieldLabel(_unitLabel, "Unit:", 8, 428);
        Place(_unit, 222, 425, 355, 29);
        _unit.Font = Font;
        _unit.Visible = false;

        StyleFieldLabel(_progLabel, "Course Progression:", 8, 502);
        Place(_prog, 222, 499, 345, 29);
        _prog.Font = Font;
        _prog.Visible = false;
        StyleFieldLabel(_passLabel, "Passed/Failed Unit:", 8, 465);
        Place(_pass, 222, 462, 355, 29);
        _pass.Font = Font;
        _pass.Visible = false;

        StyleFieldLabel(_notesLabel, "Notes:", 8, 673);
        Place(_notes, 8, 698, 872, 259);   // 14 Dec 2026 (Mockup A): taller Notes in the space below
        _notes.Font = new Font("Segoe UI", 12F);
        _notes.Multiline = true;
        _notes.Visible = false;

        Standard(_submit);
        _submit.Text = "Submit";
        _submit.Font = new Font("Segoe UI", 12F);
        Place(_submit, 126, 981, 644, 58);   // 14 Dec 2026 (Mockup A): Submit centred in the left column (8 to 888). Student Investigation (8 to 228) is shown instead of Submit, never with it
        _submit.Visible = false;
        _autoSend.Font = new Font("Segoe UI", 8.25F);
        _autoSend.TextAlign = ContentAlignment.MiddleLeft;
        Place(_autoSend, 8, 961, 240, 16);
        _autoSend.Visible = false;
        Standard(_investigation);
        _investigation.Text = "Student Investigation";
        _investigation.Font = new Font("Segoe UI", 12F);
        Place(_investigation, 8, 981, 220, 58);
        _investigation.Visible = false;

        _preview.Visible = false;
        _dates.Visible = false;
        _profile.Visible = false;
        _units.Visible = false;
        _profilingApiLabel.Visible = false;

        Controls.AddRange(new Control[]
        {
            _exit, _title, _version, _copyright, _logo,
            _profiling,
            _searchLabel, _search, _searchBtn, _orLabel, _blockLabel, _blocks,
            _selectStudentLabel, _checkUnits, _amendExemplar, _students, _unemployedWarning,
            _selectedGroup, _profilingAlert, _investigationBanner,
            _subjects, _help, _teachers, _emailSubjectLabel, _teacherNameLabel, _teacherEmail,
            _incorrectEmployment, _notEmployed, _resit, _unemployedSince, _date,
            _lateLine, _lateCount, _lateTimes, _earlyLine, _earlyCount, _earlyTimes,
            _absentLine, _absentCount, _absentTimes, _lateRegister, _absentRegister,
            _dateCommencement, _dateEarly, _dateLate, _dateOccurence, _unitAlert, _separator,
            _cardsOutstandingLabel, _cardsOutstandingValue, _cardsNotVerifiedLabel, _cardsNotVerifiedValue,
            _cardsEmployerVerifiedLabel, _cardsEmployerVerifiedValue, _lastCardLabel, _lastCardValue,
            _attLabel, _att, _timeLabel, _time, _timeHint,
            _engLabel, _eng, _unitLabel, _unit, _progLabel, _prog, _passLabel, _pass,
            _notesLabel, _notes, _autoSend, _submit, _investigation
        });
    }

    private static void Place(Control control, int x, int y, int w, int h)
    {
        control.Location = new Point(x, y);
        control.Size = new Size(w, h);
        control.AutoSize = false;
    }

    private static void Standard(Button button)
    {
        button.FlatStyle = FlatStyle.Standard;
        button.UseVisualStyleBackColor = true;
        button.BackColor = SystemColors.ButtonFace;
        button.ForeColor = SystemColors.ControlText;
        button.Cursor = Cursors.Default;
        button.Padding = new Padding(0);
    }

    private static void StyleFieldLabel(Label label, string text, int x, int y)
    {
        label.Text = text;
        label.Font = new Font("Segoe UI", 12F);
        label.AutoSize = true;
        label.Location = new Point(x, y);
        label.Padding = Padding.Empty;
        label.Visible = false;
    }

    private void ApplyLogo()
    {
        var previous = _logo.Image;
        Image? image = null;
        try { image = VuArtwork.Logo(); } catch (Exception) { image = null; }   // a damaged logo file shows no logo, never an error
        _logo.Image = image;
        previous?.Dispose();
        // 14 Dec 2026 (Mockup A): top right, fitted inside 170 x 62 (a wider page moves it right with ArrangeFullWidth)
        var box = StudentUnitsHeader.FitAt(LogoBoxLeft, LogoBoxTop, image?.Width, image?.Height);
        if (box is { } b)
        {
            _logoDesignX = b.X;
            var k = LayoutScale;
            int S(int v) => (int)Math.Round(v * k, MidpointRounding.AwayFromZero);
            Place(_logo, S(b.X), S(b.Y), S(b.X + b.Width) - S(b.X), S(b.Y + b.Height) - S(b.Y));
        }
        _logo.Visible = box is not null;       // no logo set: no empty box
        ArrangeFullWidth();
    }

    // 14 Dec 2026 (Frank: "Shrink the right column to fit the window so there's no sideways scrolling.")
    Dictionary<Control, (int X, int Y, int W, int H)>? _fitBase;
    int _fitBaseHeight, _fitExtra, _fitDrop;
    internal StudentReportingFitMode FitMode { get; private set; } = StudentReportingFitMode.Wide;
    bool _arrangingFit;

    /// <summary>Called once the page is fully built (after the employer panel and resit banner moved rows): remembers every control's place.</summary>
    internal void RememberFitBase()
    {
        _fitBase = new Dictionary<Control, (int, int, int, int)>();
        foreach (Control c in Controls) _fitBase[c] = (c.Left, c.Top, c.Width, c.Height);
        _fitBaseHeight = Height;
        MinimumSize = new Size(0, MinimumSize.Height);   // the page may become narrower than its design width (FitHome decides)
    }

    /// <summary>The resit banner's extra height (0 when hidden), so rows below it are placed from their remembered places plus this.</summary>
    internal void SetFitExtra(int extra) => _fitExtra = extra;

    Control? Header => Controls.Cast<Control>().FirstOrDefault(c => c.Name == "TeacherHomeHeader");

    /// <summary>14 Dec 2026 (Mockup A; Frank later: shrink the right column to fit the window, no sideways scrolling). The page is given the Hub
    /// page's width. At or above its design width the logo, Check Students Units and Amend/Assign Exemplar profiling email keep their distance to
    /// the right edge, the yellow Selected Student box and the right column stretch. Below it, while the left column fits, the page takes the
    /// window width: the right column shrinks to the room left, or, when it would be narrower than 400, its boxes move below the left column, full
    /// width. The top rows give way too (see FitTopRows). Only when the left column itself does not fit does the page keep its design width and
    /// scroll sideways, as before. Every place is worked out from the remembered 100% places and the page's scale, so a live scaling change matches
    /// a fresh start.</summary>
    internal void ArrangeFullWidth()
    {
        if (IsDisposed) return;
        var k = LayoutScale;
        int S(int v) => (int)Math.Round(v * k, MidpointRounding.AwayFromZero);
        if (_fitBase is null)
        {   // still building: Mockup A placement only
            var d0 = Math.Max(0, Width - S(FormWidth));
            _logo.Left = S(_logoDesignX) + d0;
            _selectedGroup.Width = S(FormWidth - LeftColumnLeft) - S(LeftColumnLeft) + d0;
            _selectedStudent.Width = S(8 + FormWidth - 32) - S(8) + d0;
            _summary.Width = S(FormWidth - PageMargin) - S(SummaryLeft) + d0;
            return;
        }
        var rightPx = _summary.FitWidthAt(k);   // 14 Dec 2026: as wide as the longest unit code and name needs, measured with the real font at this scale
        var cols = StudentReportingFit.Plan(Width, k, rightPx);
        var mode = cols.Mode;
        FitMode = mode;
        var delta = mode == StudentReportingFitMode.Sideways ? 0 : Width - S(FormWidth);
        var wide = mode == StudentReportingFitMode.Wide;
        var dx = cols.LeftWidth - S(LeftColumnWidth);   // how much wider the left side is than its 100% design width
        if (_arrangingFit) return;
        _arrangingFit = true;
        SuspendLayout();
        try
        {
            // back to the remembered places (plus the resit rows), so every arrangement starts from the same layout
            foreach (var (c, b) in _fitBase)
            {
                if (c.IsDisposed || c.Parent != this) continue;
                var top = S(b.Y) + (_belowResit.ContainsKey(c) ? _fitExtra : 0);
                if (!c.AutoSize) c.SetBounds(S(b.X), top, S(b.X + b.W) - S(b.X), S(b.Y + b.H) - S(b.Y));
                else c.Location = new Point(S(b.X), top);
            }
            _fitDrop = 0;
            _profiling.MaximumSize = new Size(S(340), 0);
            PlaceStudentButtons(_byEmployer.Visible, _bulkCompletion.Visible);
            var pageW = mode == StudentReportingFitMode.Sideways ? S(FormWidth) : Width;
            WidenStudentRow(pageW, k);   // 14 Dec 2026 (fixes): the whole ID, name and email of the longest student when the row has room
            _logo.Left = S(_logoDesignX) + delta;
            _selectedGroup.Width = S(FormWidth - LeftColumnLeft) - S(LeftColumnLeft) + delta;
            _selectedStudent.Width = S(8 + FormWidth - 32) - S(8) + delta;
            if (delta < 0) FitTopRows(pageW, k);
            var baseHeight = S(_fitBaseHeight) + _fitExtra;
            StretchLeftSide(dx, k);
            KeepCardValuesClear(k);   // 14 Dec 2026 (fixes): a card value never sits under its caption (64 showed as 4)
            _fitDrop = ArrangeAlertRow(cols.LeftWidth, k);
            if (wide)
            {   // the units list, then Why and Attendance under it, in the fixed right column beside the stretched left side
                _summary.SetBounds(cols.SummaryLeft, _summary.Top, cols.SummaryWidth, baseHeight + _fitDrop - S(PageMargin) - _summary.Top);
                if (Height != baseHeight + _fitDrop) Height = baseHeight + _fitDrop;
            }
            else
            {   // below the Submit section, the full page width (the left side's width), as tall as the three boxes need
                var top = baseHeight - S(PageMargin) + _fitDrop + S(ColumnGap);
                var h = _summary.PreferredHeight(cols.SummaryWidth);
                _summary.SetBounds(cols.SummaryLeft, top, cols.SummaryWidth, h);
                Height = top + h + S(PageMargin);
            }
            // hidden controls still count towards the page's scroll area: keep them inside the page width
            if (delta < 0)
                foreach (Control c in Controls)
                    if (!c.Visible && c.Right > pageW - S(PageMargin) && c.Left < pageW - S(PageMargin))
                    {
                        if (c is Button && c.Width <= pageW - S(PageMargin) - S(LeftColumnLeft)) c.Left = pageW - S(PageMargin) - c.Width;
                        else c.Width = Math.Max(S(20), pageW - S(PageMargin) - c.Left);
                    }
            MinimumSize = new Size(0, Height);
            KeepListsOnTop();
        }
        finally { _arrangingFit = false; ResumeLayout(true); }
    }

    /// <summary>14 Dec 2026 (fixes): the closed "Select a student from list" shows the whole "ID - name - email" of the longest student in the
    /// list (and of the picked caption) when the student row has room for it, up to the page's right margin. Students by employer and
    /// Add to completion list... move right with it. Worked out from the real font at this scale each time, so a live scaling change matches
    /// a fresh start. On a narrow page FitStudentRow still shortens the list afterwards (its text ends in ... as before).</summary>
    void WidenStudentRow(int pageW, double k)
    {
        if (!_students.Visible) return;
        var need = _students.WidthToShowAll();
        var room = pageW - (int)Math.Round(PageMargin * k, MidpointRounding.AwayFromZero) - StudentsRowEnd(k, false);
        var extra = SrDpiLayout.StudentListGrowth(_students.Width, need, room);
        if (extra <= 0) return;
        _students.Width += extra;
        if (_byEmployer.Visible) _byEmployer.Left += extra;
        if (_bulkCompletion.Visible) _bulkCompletion.Left += extra;
    }

    /// <summary>14 Dec 2026 (fixes): each Exemplar card value starts after its caption's right edge. The captions are 12 pt and grow a little
    /// faster than the scale, and the caption (in front) painted over the first digits of the value ("Cards Submitted (Not
    /// verified): 64" showed 4, "Last Card Submission: 29/12/2025" showed 9/12/2025).</summary>
    void KeepCardValuesClear(double k)
    {
        foreach (var (caption, value) in new (Label, Label)[]
        {
            (_cardsOutstandingLabel, _cardsOutstandingValue), (_cardsNotVerifiedLabel, _cardsNotVerifiedValue),
            (_cardsEmployerVerifiedLabel, _cardsEmployerVerifiedValue), (_lastCardLabel, _lastCardValue),
        })
        {
            var left = SrDpiLayout.ValueLeft(caption.Left, caption.Width, value.Left);
            if (value.Left != left) value.Left = left;
        }
    }

    /// <summary>14 Dec 2026 (fixes): a drop-down list (block group, student, email subject, teacher and the report lists) is never painted over by a
    /// control that overlaps it and sits in front of it, so its bottom edge and arrow always show.</summary>
    void KeepListsOnTop()
    {
        foreach (var list in new Control[] { _blocks, _students, _subjects, _teachers, _att, _eng, _prog, _unit, _pass })
        {
            if (list.IsDisposed || !list.Visible || list.Parent != this) continue;
            var mine = Controls.GetChildIndex(list);
            foreach (Control other in Controls)
                if (other != list && other.Visible && Controls.GetChildIndex(other) < mine && other.Bounds.IntersectsWith(list.Bounds)) { list.BringToFront(); break; }
        }
    }

    /// <summary>14 Dec 2026 (Frank approved fit-right): the left side fills the width the right column leaves. The controls the mockup stretches
    /// get <paramref name="dx"/> wider, the ones it keeps at the right of the left side move right by it, Submit stays centred, and the rest
    /// keep their places. The employer panel spreads its two columns of details and keeps Email this employer at its right.</summary>
    void StretchLeftSide(int dx, double k)
    {
        if (dx <= 0) { _employerPanel.FitWidth(_employerPanel.Width, k); return; }
        foreach (var c in new Control[] { _profilingAlert, _separator, _notes, _employerPanel }) c.Width += dx;
        foreach (var c in new Control[]
        {
            _help, _teacherNameLabel, _teachers, _teacherEmail,
            _lateLine, _lateCount, _lateTimes, _lateRegister, _earlyLine, _earlyCount, _earlyTimes, _absentLine, _absentCount, _absentTimes, _absentRegister,
            _cardsNotVerifiedLabel, _cardsNotVerifiedValue, _lastCardLabel, _lastCardValue,
        }) c.Left += dx;
        _submit.Left += dx / 2;
        _employerPanel.FitWidth(_employerPanel.Width, k);
    }

    /// <summary>14 Dec 2026 (Frank): Amend/Assign Exemplar profiling email at the far left and Check Students Units at the far right of the alert row
    /// (the row between the yellow Selected Student box and the Employer and training contract box), with the red EXEMPLAR PROFILING ALERT!
    /// centred between them (the label leaves the same room each side, so the text stays centred over the left side). The buttons keep their
    /// text, size and visibility rules and the row keeps its place with no alert. When the alert text is wider than the room between the buttons
    /// (a narrow font or large text), the row gets a second line: the buttons stay on the first line and the alert takes the whole second line.
    /// Returns how far everything below the row moves down (0 on one line).</summary>
    int ArrangeAlertRow(int leftWidth, double k)
    {
        int S(int v) => (int)Math.Round(v * k, MidpointRounding.AwayFromZero);
        var left = S(LeftColumnLeft);
        var rowTop = _profilingAlert.Top;
        _amendExemplar.Location = new Point(left, rowTop);
        _checkUnits.Location = new Point(left + leftWidth - _checkUnits.Width, rowTop);
        var room = Math.Max(_amendExemplar.Width, _checkUnits.Width) + S(AlertRowGap);
        var labelW = leftWidth - 2 * room;
        var textW = TextRenderer.MeasureText(_profilingAlert.Text, _profilingAlert.Font, Size.Empty, TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding).Width + S(4);
        var drop = 0;
        if (_profilingAlert.Visible && textW > labelW)
        {
            var line = Math.Max(_amendExemplar.Height, _checkUnits.Height) + S(2);
            _profilingAlert.SetBounds(left, rowTop + line, leftWidth, _profilingAlert.Height);
            drop = line;
        }
        else _profilingAlert.SetBounds(left + room, rowTop, labelW, _profilingAlert.Height);
        if (drop > 0)
        {
            var alertY = _fitBase![_profilingAlert].Y;
            foreach (var (c, b) in _fitBase)
            {
                if (c.IsDisposed || c.Parent != this || c == _summary || c == _logo || c == _profilingAlert || c == _amendExemplar || c == _checkUnits) continue;
                if (b.Y > alertY) c.Top += drop;
            }
        }
        return drop;
    }

    /// <summary>Rows above the yellow box (search row, student row, warning) when the page is narrower than its design: the block group list and the
    /// student list give way (down to a readable width), the Profiling API line moves left of the logo and wraps, the logo moves into the yellow
    /// box at its right end when it cannot fit on the top row, and Check Students Units and Amend/Assign move to a line of their own under the
    /// student row when the student list cannot give enough room.</summary>
    void FitTopRows(int pageW, double k)
    {
        int S(int v) => (int)Math.Round(v * k, MidpointRounding.AwayFromZero);
        var gap = S(8);
        var right = pageW - S(PageMargin);
        var header = Header;
        var headerRight = header?.Right ?? S(4);
        if (_blocks.Right > right) _blocks.Width = Math.Max(S(170), right - _blocks.Left);
        // 14 Dec 2026 (Mockup A): still too wide at the narrowest page: the Search student box gives way too (down to 150), the rest of the row follows it
        var over = _blocks.Right - right;
        var give = Math.Min(over, Math.Max(0, _search.Width - S(150)));
        if (give > 0)
        {
            _search.Width -= give;
            foreach (var c in new Control[] { _searchBtn, _orLabel, _blockLabel, _blocks }) c.Left -= give;
        }
        var profW = _profiling.Visible ? _profiling.Width : 0;
        var logoOnTop = true;
        if (_logo.Visible)
        {
            var need = headerRight + gap + (profW > 0 ? Math.Min(profW, S(200)) + gap : 0) + S(StudentUnitsHeader.BoxWidth);
            logoOnTop = need <= right;
        }
        if (_logo.Visible && !logoOnTop)
        {   // into the yellow box, right end, vertically centred; the student's name keeps the middle of the rest
            _logo.Left = _selectedGroup.Right - gap - _logo.Width;
            _logo.Top = _selectedGroup.Top + Math.Max(0, (_selectedGroup.Height - _logo.Height) / 2);
            _logo.BringToFront();
            _selectedStudent.Width = Math.Max(S(100), _selectedGroup.Width - 2 * S(8) - (_logo.Width + 2 * gap));
        }
        else if (_logo.Visible) _logo.Left = right - S(StudentUnitsHeader.BoxWidth) + (S(_logoDesignX) - S(LogoBoxLeft));
        if (_profiling.Visible)
        {
            var limit = (_logo.Visible && logoOnTop ? right - S(StudentUnitsHeader.BoxWidth) : right) - gap;
            var room = limit - (headerRight + gap);
            if (_profiling.Right > limit && room >= S(120))
            {
                _profiling.MaximumSize = new Size(Math.Max(S(120), room), 0);
                _profiling.Left = Math.Max(headerRight + gap, limit - _profiling.Width);
            }
            else if (_profiling.Right > limit)
            {   // no room beside the header: under the header, left
                _profiling.Left = S(LeftColumnLeft);
                _profiling.Top = (header?.Bottom ?? S(40)) + S(2);
            }
        }
        // 14 Dec 2026 (Frank): Check Students Units and Amend/Assign moved to the alert row (ArrangeAlertRow), so the student row only has to end inside the page
        FitStudentRow(right, k);
    }

    int StudentsRowEnd(double k, bool shrunk)
    {
        var end = _students.Visible ? _students.Right : _students.Left;
        if (_byEmployer.Visible) end = Math.Max(end, _byEmployer.Right);
        if (_bulkCompletion.Visible) end = Math.Max(end, _bulkCompletion.Right);
        if (shrunk && _students.Visible)
        {
            var minW = (int)Math.Round(220 * k, MidpointRounding.AwayFromZero);
            end -= Math.Max(0, _students.Width - minW);
        }
        return end;
    }

    /// <summary>Shortens the student list so the student row ends at <paramref name="end"/>.</summary>
    void FitStudentRow(int end, double k)
    {
        if (!_students.Visible) return;
        var over = StudentsRowEnd(k, false) - end;
        if (over <= 0) return;
        var newW = Math.Max((int)Math.Round(160 * k, MidpointRounding.AwayFromZero), _students.Width - over);
        var shift = _students.Width - newW;
        _students.Width = newW;
        if (_byEmployer.Visible) _byEmployer.Left -= shift;
        if (_bulkCompletion.Visible) _bulkCompletion.Left -= shift;
    }
}

internal static class VuArtwork
{
    public static event EventHandler? Changed;

    public static string Source { get; private set; } = VuLogo.DefaultSourceLabel;

    public static Image? Logo() => ToImage(_currentBytes ?? VuLogo.DefaultBytes());

    public static Image? ToImage(byte[]? bytes)
    {
        if (bytes is null || bytes.Length == 0) return null;
        using var stream = new MemoryStream(bytes, writable: false);
        using var raw = Image.FromStream(stream);
        return new Bitmap(raw);
    }

    public static async Task RefreshAsync(ISiteStore store, bool testMode, CancellationToken cancellationToken = default)
    {
        var image = await VuLogo.LoadAsync(store, testMode, cancellationToken).ConfigureAwait(false);
        _currentBytes = image.Bytes;
        Source = image.Source;
        Changed?.Invoke(null, EventArgs.Empty);
    }

    private static byte[]? _currentBytes;
}
