using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

internal sealed partial class StudentUnitsForm
{
    private readonly PictureBox _logo = new() { SizeMode = PictureBoxSizeMode.Zoom };
    private readonly Label _title = new();
    private readonly Label _version = new();
    private readonly Label _copyright = new();
    private readonly Button _close = new();
    private readonly Label _selectedCaption = new();
    private readonly GroupBox _selectedGroup = new();
    private readonly Label _unitsDate = new();
    private readonly Label _expHint = new();
    private readonly Label _demoHint = new();
    private readonly Label _expHead1 = new();
    private readonly Label _demoHead1 = new();
    private readonly Label _expHead2 = new();
    private readonly Label _demoHead2 = new();
    private readonly Label _gatingNote = new();
    private StudentUnitsLayoutPlan? _layoutPlan;

    private void BuildV32Layout()
    {
        UiTheme.ApplyFormDefaults(this);
        AutoScaleMode = AutoScaleMode.None;
        AutoScroll = true;
        BackColor = SystemColors.GradientActiveCaption;
        ClientSize = new Size(1415, 1006);
        StartPosition = FormStartPosition.CenterParent;
        Text = "Student Units";
        Font = new Font("Segoe UI", 9F);
        Padding = Padding.Empty;

        _logo.Name = "StudentUnitsLogo";
        VuArtwork.Changed += OnLogoChanged;
        FormClosed += (_, _) => VuArtwork.Changed -= OnLogoChanged;

        _title.Text = "Student Unit Report";
        _title.Font = new Font("Segoe UI", 24F);
        _title.AutoSize = true;
        _title.Location = new Point(609, 25);
        ApplyLogo();   // 4.0.0: places the logo top left and centres the title across the page (StudentUnitsHeader)

        Standard(_close);
        _close.Text = "Close";
        _close.BackColor = SystemColors.ButtonFace;
        Place(_close, 1209, 42, 171, 46);
        _close.Click += (_, _) => Close();

        _version.Text = AppVersion.Current;
        _version.TextAlign = ContentAlignment.MiddleCenter;
        Place(_version, StudentUnitsHeader.CentreLeft(179), 70, 179, 18);

        _copyright.Text = "Copyright © " + DateTime.Today.Year + " by Frank Offer";
        _copyright.AutoSize = true;
        _copyright.Location = new Point(0, 85);
        CentreOnPage(_copyright);

        _alert.Font = new Font("Segoe UI", 18F, FontStyle.Bold);
        _alert.ForeColor = Color.Red;
        _alert.TextAlign = ContentAlignment.MiddleCenter;
        _alert.AutoSize = false;
        _alert.MaximumSize = Size.Empty;
        _alert.Padding = Padding.Empty;
        Place(_alert, StudentUnitsHeader.CentreLeft(550), 115, 550, 46);

        _selectedCaption.Text = "Selected Student";
        _selectedCaption.AutoSize = true;
        _selectedCaption.Location = new Point(0, 167);
        CentreOnPage(_selectedCaption);

        _selectedGroup.Text = "Selected Student";
        _selectedGroup.BackColor = Color.FromArgb(255, 255, 192);
        Place(_selectedGroup, StudentUnitsHeader.CentreLeft(907), 186, 907, 64);

        _student.Font = new Font("Segoe UI", 14.25F);
        _student.BackColor = Color.FromArgb(255, 255, 192);
        _student.ForeColor = Color.Red;
        _student.TextAlign = ContentAlignment.MiddleCenter;
        _student.AutoSize = false;
        _student.MaximumSize = Size.Empty;
        _student.Size = new Size(891, 34);
        _student.Location = new Point(8, 20);
        _selectedGroup.Controls.Add(_student);
        _student.BringToFront();

        _unitsDate.TextAlign = ContentAlignment.MiddleCenter;
        Place(_unitsDate, StudentUnitsHeader.CentreLeft(907), 255, 907, 23);

        _profilingLabel.Text = "Profiling data not loaded.";
        _profilingLabel.TextAlign = ContentAlignment.MiddleCenter;
        _profilingLabel.AutoSize = false;
        _profilingLabel.MaximumSize = Size.Empty;
        _profilingLabel.Padding = Padding.Empty;
        Place(_profilingLabel, StudentUnitsHeader.CentreLeft(907), 278, 907, 23);

        _expHint.Text = "Experience: Range of work student has been exposed to and the total hours spent";
        _expHint.AutoSize = true;
        _expHint.Location = new Point(0, 305);
        CentreOnPage(_expHint);
        _demoHint.Text = "Demonstration: Shows the repetitions/how many times the student has done each task";
        _demoHint.AutoSize = true;
        _demoHint.Location = new Point(0, 327);   // 4.0.0 (10:52am): below the Experience line, not clipped by it
        CentreOnPage(_demoHint);

        _expHead1.Text = "Experience";
        _expHead1.AutoSize = true;
        _expHead1.Location = new Point(21, 349);
        _demoHead1.Text = "Demonstration";
        _demoHead1.AutoSize = true;
        _demoHead1.Location = new Point(90, 349);
        _expHead2.Text = "Experience";
        _expHead2.AutoSize = true;
        _expHead2.Location = new Point(681, 349);
        _demoHead2.Text = "Demonstration";
        _demoHead2.AutoSize = true;
        _demoHead2.Location = new Point(750, 349);

        _addressLabel.Text = "Insert Students Address:";
        _addressLabel.AutoSize = true;
        _addressLabel.Location = new Point(0, 753);
        CentreOnPage(_addressLabel);
        _addressLabel.Visible = false;
        Place(_address, StudentUnitsHeader.CentreLeft(690), 771, 690, 23);
        _address.Visible = false;
        _teacherLabel.Text = "Authorized Teacher:";
        _teacherLabel.AutoSize = true;
        _teacherLabel.Visible = false;
        Place(_teachers, 0, 800, 361, 23);
        CentreTeacherRow();
        _teachers.Visible = false;
        _whichAssessment.Text = LeaGating.WhichAssessmentLabel;
        _whichAssessment.AutoSize = true;
        _whichAssessment.AutoEllipsis = false;
        _whichAssessment.MaximumSize = Size.Empty;
        _whichAssessment.UseMnemonic = false;
        _whichAssessment.Location = new Point(0, 842);
        CentreOnPage(_whichAssessment);
        _whichAssessment.Visible = false;
        _safe.Text = "Authority to attempt: Safe Working Practice (SWP) and Licenced Electrican's Theory (LET) Assessment";
        _safe.AutoSize = true;
        _safe.Location = new Point(0, 860);
        CentreOnPage(_safe);
        _safe.Visible = false;
        _licensed.Text = "Authorisation to attempt: Licenced Electrican's Practical (LEP) Assessment";
        _licensed.AutoSize = true;
        _licensed.Location = new Point(0, 885);
        CentreOnPage(_licensed);
        _licensed.Visible = false;

        _below85.Text = LeaGating.Below85Text;
        _below85.AutoSize = true;
        _below85.MaximumSize = Size.Empty;
        _below85.ForeColor = Color.Black;
        _below85.Location = new Point(0, 907);
        CentreOnPage(_below85);
        _below85.Visible = false;
        _below100.Text = LeaGating.Below100Text;
        _below100.AutoSize = true;
        _below100.MaximumSize = Size.Empty;
        _below100.ForeColor = Color.Black;
        _below100.Location = new Point(0, 907);
        CentreOnPage(_below100);
        _below100.Visible = false;

        Standard(_generate);
        _generate.Text = "Generate Authority to sit letter";
        Place(_generate, 365, 925, 283, 68);
        _generate.Visible = false;
        Standard(_emailProfiling);
        _emailProfiling.Text = "Email Profiling Correspondance";
        Place(_emailProfiling, 553, 925, 283, 67);
        _emailProfiling.Visible = false;
        Standard(_emailLea);
        _emailLea.Text = "Email Authority to sit letter";
        Place(_emailLea, 774, 925, 283, 67);
        _emailLea.Visible = false;

        var added = new List<Control>
        {
            _logo, _title, _close, _version, _copyright, _alert, _selectedCaption, _selectedGroup,
            _unitsDate, _profilingLabel, _expHint, _demoHint, _expHead1, _demoHead1, _expHead2, _demoHead2,
            _addressLabel, _address, _teacherLabel, _teachers, _whichAssessment, _safe, _licensed,
            _below85, _below100, _generate, _emailProfiling, _emailLea
        };

        // test18: the unit area comes from the student's qualification. UEE30820 uses the test17 positions and wording.
        var plan = StudentUnitsLayoutPlanner.Build(_qualification);
        _layoutPlan = plan;
        foreach (var slot in plan.Slots)
        {
            var exp = ScoreBox();
            Place(exp, slot.ExpX, slot.ExpY, UnitSlot.ScoreWidth, UnitSlot.ScoreHeight);
            _experience[slot.Code] = exp;
            added.Add(exp);
            var demo = ScoreBox();
            Place(demo, slot.DemoX, slot.DemoY, UnitSlot.ScoreWidth, UnitSlot.ScoreHeight);
            _demonstration[slot.Code] = demo;
            added.Add(demo);
            // 2.0.0: AutoCheck off, so a click never changes the tick before the Admin Override password is accepted (OnUnitClicked).
            var box = new CheckBox { AutoSize = true, Text = slot.Text, UseVisualStyleBackColor = true, UseMnemonic = false, AutoCheck = false };
            box.Location = new Point(slot.BoxX, slot.BoxY);
            var captured = slot.Code;
            box.Click += (_, _) => OnUnitClicked(box);
            box.CheckedChanged += async (_, _) => await OnUnitToggledAsync(captured, box);
            _boxes[slot.Code] = box;
            added.Add(box);
        }

        _expHead2.Visible = _demoHead2.Visible = plan.ShowRightHeadings;
        _gatingNote.Text = Qualifications.NoGatingMessage;
        _gatingNote.ForeColor = UiTheme.Accent;
        _gatingNote.TextAlign = ContentAlignment.MiddleCenter;
        _gatingNote.AutoSize = false;
        Place(_gatingNote, StudentUnitsHeader.CentreLeft(907), 753, 907, 46);
        _gatingNote.Visible = false;
        added.Add(_gatingNote);

        if (plan.LowerPanelShift > 0)
        {
            foreach (var c in new Control[]
                     {
                         _addressLabel, _address, _teacherLabel, _teachers, _whichAssessment, _safe, _licensed,
                         _below85, _below100, _generate, _emailProfiling, _emailLea, _gatingNote
                     })
                c.Top += plan.LowerPanelShift;
            ClientSize = new Size(ClientSize.Width, plan.ClientHeight);
        }

        // 3.0.0 J and AQ: the not-authorised note, the earlier letter note and the Letter row sit above the buttons, which move down.
        BuildLetterTools(added, _generate.Top);
        foreach (var b in new Control[] { _generate, _emailProfiling, _emailLea }) b.Top += LetterRowsHeight;
        ClientSize = new Size(ClientSize.Width, ClientSize.Height + LetterRowsHeight);

        Controls.AddRange(added.ToArray());
        // 4.0.0 (Frank 23 Nov 2:40pm, mockups 05 and 06 approved 2:52pm): no version or copyright, Hub colours and flat buttons.
        // 4.0.0 (Frank 29 Nov 2026, mockup student-unit-report-logo.png approved): the Branding logo is back, top left (ApplyLogo).
        foreach (var c in new Control[] { _version, _copyright }) c.Visible = false;
        UiTheme.HubRestyle(this, _generate);
    }

    private static Label ScoreBox() => new()
    {
        Text = "N/A",
        TextAlign = ContentAlignment.MiddleCenter,
        BackColor = Color.FromArgb(255, 255, 204),
        AutoSize = false
    };

    private static void Place(Control control, int x, int y, int w, int h)
    {
        control.Location = new Point(x, y);
        control.Size = new Size(w, h);
        control.AutoSize = false;
    }

    /// <summary>4.0.0 (Frank, 6 Dec 2026 10:48am): sits the control on the Student Unit Report centre line (form width / 2).</summary>
    static void CentreOnPage(Control c)
    {
        var w = c.AutoSize ? Math.Max(1, c.PreferredSize.Width) : c.Width;
        c.Left = StudentUnitsHeader.CentreLeft(w);
    }

    /// <summary>19 Dec 2026 (Frank: the address box and Authorized Teacher dropdown are too far right): after the wide-page spread, put the
    /// Insert Students Address box on the page centre line, and the Authorized Teacher label and dropdown side by side as one centred row.
    /// Uses the form's current width, so it stays centred on resize and at any DPI scaling.</summary>
    internal void AlignAddressAndTeacher()
    {
        var page = ClientSize.Width;
        if (page <= 0) return;
        SrDpi.Silently(this, () =>
        {
            _address.Left = Math.Max(0, (page - _address.Width) / 2);
            _addressLabel.Left = Math.Max(0, (page - _addressLabel.Width) / 2);
            var k = SrDpi.ScaleOf(this);
            var gap = (int)Math.Round(8 * (k > 0 ? k : 1));
            var lw = _teacherLabel.Width;
            var left = Math.Max(0, (page - (lw + gap + _teachers.Width)) / 2);
            _teacherLabel.Left = left;
            _teachers.Left = left + lw + gap;
            _teacherLabel.Top = _teachers.Top + Math.Max(0, (_teachers.Height - _teacherLabel.Height) / 2);
        });
    }

    /// <summary>The address box, its label, the Authorized Teacher label and its dropdown (placed by <see cref="AlignAddressAndTeacher"/>).</summary>
    internal bool IsAddressOrTeacherControl(Control c) =>
        ReferenceEquals(c, _address) || ReferenceEquals(c, _addressLabel) || ReferenceEquals(c, _teacherLabel) || ReferenceEquals(c, _teachers);

    /// <summary>True when the address box and the Authorized Teacher row are on the page centre line.</summary>
    internal bool AddressAndTeacherAligned()
    {
        var page = ClientSize.Width;
        if (page <= 0) return true;
        var k = SrDpi.ScaleOf(this);
        var gap = (int)Math.Round(8 * (k > 0 ? k : 1));
        var left = Math.Max(0, (page - (_teacherLabel.Width + gap + _teachers.Width)) / 2);
        return Math.Abs(_address.Left - Math.Max(0, (page - _address.Width) / 2)) <= 1
            && Math.Abs(_teacherLabel.Left - left) <= 1
            && Math.Abs(_teachers.Left - (left + _teacherLabel.Width + gap)) <= 1;
    }

    /// <summary>The Authorized Teacher label and list sit as one row on the centre line.</summary>
    void CentreTeacherRow()
    {
        var lw = Math.Max(1, _teacherLabel.PreferredSize.Width);
        const int gap = 8, cw = 361;
        var left = StudentUnitsHeader.CentreLeft(lw + gap + cw);
        _teacherLabel.Location = new Point(left, 803);
        _teachers.Location = new Point(left + lw + gap, 800);
    }

    private static void Standard(Button button)
    {
        button.FlatStyle = FlatStyle.Standard;
        button.UseVisualStyleBackColor = true;
        button.BackColor = SystemColors.ButtonFace;
        button.ForeColor = SystemColors.ControlText;
        button.Cursor = Cursors.Default;
        button.Padding = Padding.Empty;
    }

    private void OnLogoChanged(object? sender, EventArgs e)
    {
        if (IsHandleCreated && !IsDisposed) BeginInvoke(ApplyLogo);
    }

    private void ApplyLogo()
    {
        var previous = _logo.Image;
        Image? image = null;
        try { image = VuArtwork.Logo(); } catch (Exception) { image = null; }   // a damaged logo file shows no logo, never an error
        _logo.Image = image;
        previous?.Dispose();
        var box = StudentUnitsHeader.LogoBounds(image?.Width, image?.Height);
        if (box is { } b) Place(_logo, b.X, b.Y, b.Width, b.Height);
        _logo.Visible = box is not null;
        _title.Location = new Point(StudentUnitsHeader.TitleLeftCentered(TitleWidth(), box is not null), StudentUnitsHeader.TitleTop);
    }

    private int TitleWidth()
    {
        var font = _title.Font ?? new Font("Segoe UI", 24F);
        return TextRenderer.MeasureText(_title.Text, font, new Size(int.MaxValue, int.MaxValue),
            TextFormatFlags.NoPadding | TextFormatFlags.SingleLine).Width;
    }
}
