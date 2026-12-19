using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

internal sealed partial class StudentUnitsForm : Form
{
    private readonly AppSession _session;
    private readonly IMailSender _mail;
    private readonly string _studentId;
    private readonly Dictionary<string, CheckBox> _boxes = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, Label> _experience = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, Label> _demonstration = new(StringComparer.OrdinalIgnoreCase);
    private readonly Label _alert = new() { AutoSize = true, Font = UiTheme.BannerFont, Padding = new Padding(0, 4, 0, 8), MaximumSize = new Size(820, 0) };
    private readonly Label _student = new() { AutoSize = true, Font = UiTheme.BannerFont, MaximumSize = new Size(820, 0) };
    private readonly Label _profilingLabel = new() { AutoSize = true, MaximumSize = new Size(820, 0), Padding = new Padding(0, 4, 0, 4) };
    private readonly TextBox _address = new() { Width = 520, BorderStyle = BorderStyle.FixedSingle };
    private readonly ComboBox _teachers = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 320 };
    private readonly Label _addressLabel = new() { AutoSize = true, Text = "Insert student's address:" };
    private readonly Label _teacherLabel = new() { AutoSize = true, Text = "Authorised teacher:" };
    private readonly Label _whichAssessment = new() { AutoSize = true, Text = LeaGating.WhichAssessmentLabel };
    private readonly CheckBox _safe = new() { AutoSize = true, Text = LeaGating.SafeAssessmentLabel };
    private readonly CheckBox _licensed = new() { AutoSize = true, Text = LeaGating.LicensedAssessmentLabel };
    private readonly Button _generate = UiTheme.PrimaryButton("Generate Authority to Sit");
    private readonly Button _emailLea = UiTheme.SecondaryButton("Email Authority to Sit");
    private readonly Button _emailProfiling = UiTheme.SecondaryButton("Email Profiling Correspondence");
    private readonly Label _below85 = new() { AutoSize = true, ForeColor = UiTheme.Error, MaximumSize = new Size(820, 0), Text = LeaGating.Below85Text };
    private readonly Label _below100 = new() { AutoSize = true, ForeColor = UiTheme.Error, MaximumSize = new Size(820, 0), Text = LeaGating.Below100Text };
    private readonly FlowLayoutPanel _lea = new() { AutoSize = true, WrapContents = true, FlowDirection = FlowDirection.TopDown };

    /// <summary>True only while a click the gate allowed is changing the tick, so only that change is saved.</summary>
    private bool _applying;
    private bool _loading;
    private StudentProfile? _profile;
    private ProfilingSnapshot? _profiling;
    private LeaThresholds _thresholds = LeaThresholds.V32Defaults;
    private bool _leaBusy;
    private readonly LeaBusyState _leaUi = new();

    public string AlertText => _alert.Text;

    private readonly QualificationDefinition _qualification;

    private readonly StudentUnitsOptions? _options;
    private IReadOnlySet<string> _overridden = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

    public StudentUnitsForm(AppSession session, string studentId, IMailSender? mailSender = null, QualificationDefinition? qualification = null, StudentUnitsOptions? options = null)
    {
        _session = session;
        _options = options;
        _studentId = studentId;
        _mail = mailSender ?? (TrainingHooks.DemoActive ? new DemoMailSender() : new OutlookMailSender());   // 3.0.0 item 14: simulated in Demo mode
        // test18: units, completion order and Authority to Sit rules follow the student's qualification (UEE30820 by default).
        _qualification = qualification ?? Qualifications.Uee30820;

        BuildV32Layout();
        InitEmployerPanel();   // 4.0.0 #27 #28
        CaptureDesignBounds();   // 4.0.0 (6 Dec 2026): before the inline host takes its snapshot
        _generate.Click += async (_, _) => await GenerateLeaAsync(email: false);
        _emailLea.Click += async (_, _) => await GenerateLeaAsync(email: true);
        _emailProfiling.Click += async (_, _) => await EmailProfilingCorrespondenceAsync();
        _safe.CheckedChanged += (_, _) => UpdateLeaUi();
        _licensed.CheckedChanged += (_, _) => UpdateLeaUi();
        _address.TextChanged += (_, _) => UpdateLeaUi();
        Load += async (_, _) => await LoadStudentAsync();
        Shown += (_, _) => { if (TopLevel) UiTheme.FitToWorkingArea(this); };   // 4.0.0: skip when hosted inline (ShowAsync)
        Shown += (_, _) => TrainingHooks.Fire(TrainingHook.SrUnitsWindow);   // 3.0.0 item 14
    }

    private async Task LoadStudentAsync()
    {
        _loading = true;
        try
        {
            var roster = new TeacherRoster(_session.Store);
            await roster.ReloadAsync();
            _thresholds = await LeaThresholdStore.LoadAsync(_session.Store);
            _profile = roster.GetProfile(_studentId);
            // 3.0.0 J: who may generate and sign, read each time the window opens.
            _authority = SafeAuthority();
            ApplyTickAccess();   // 4.0.0
            _student.Text = _profile is null
                ? "Student " + _studentId
                : _profile.StudentId + " - " + _profile.GivenName + " " + _profile.FamilyName +
                  (string.IsNullOrWhiteSpace(_profile.PersonalEmail) ? "" : " - " + _profile.PersonalEmail);
            if (roster.UnitsDatabaseDate is { } unitsDate)
                _unitsDate.Text = "Database Current as of: " + unitsDate.ToString("dd/MM/yyyy", CultureInfo.GetCultureInfo("en-AU"));
            else
                _unitsDate.Text = "";

            var flags = _profile?.UnitFlags ?? new Dictionary<string, bool>();
            foreach (var pair in _boxes)
                pair.Value.Checked = flags.TryGetValue(pair.Key, out var on) && on;

            // 1.1.0: unit tick overrides from the Authority to Sit applications page (only while that tick is on). Shown ticked and
            // marked overridden, not editable here. An override the Unit Report has caught up with is cleared automatically.
            await ApplyOverridesAsync(flags);

            _address.Text = _profile?.Address ?? "";
            // 3.0.0 J: the Authorised teacher box lists authorised signers only (a ticked teacher: their own name).
            if (_authority.Authorised) FillSigners();
            else _teachers.Items.Clear();
            // 3.0.0 AQ: a former student with no unit data opens in letter-only mode (authorised users only).
            if (LetterOnlyMode.Applies(_authority.Authorised, _profile) && (_profile is null || _options?.Earlier is not null))
                EnterLetterOnly();

            await ShowStudentsAsync();   // 4.0.0 #27 #28
            PaintProfilingScores();
            _profilingLabel.Text = LeaGating.ApiUnavailableText;
            _profilingLabel.ForeColor = UiTheme.Warn;
            RefreshAlert();
            UpdateLeaUi();
            // 3.0.0 AQ: authorised users only, in the background (an unauthorised user makes no lookup).
            StartEarlierLetterSearch();
            await RefreshProfilingAsync(quiet: true);
            // 1.1.0: opened from Authority to Sit applications with the applied-for assessment ticked.
            if (_options?.Assessment == AtsAssessment.SwpLet) _safe.Checked = true;
            if (_options?.Assessment == AtsAssessment.Lep) _licensed.Checked = true;
            UpdateLeaUi();
        }
        finally
        {
            _loading = false;
        }
        if (_options?.AutoStartEmail is bool email)
            BeginInvoke(new Action(async () => await GenerateLeaAsync(email)));
    }

    private async Task ApplyOverridesAsync(IReadOnlyDictionary<string, bool> flags)
    {
        IReadOnlyList<UnitTickOverride> overrides;
        try { overrides = await _session.UnitTickOverridesAsync(_studentId); }
        catch (Exception ex) when (ex is not OperationCanceledException) { LeaLog.Write("Unit tick overrides could not be read: " + ex.GetType().Name); return; }
        if (overrides.Count == 0) return;
        foreach (var gone in UnitTickOverrides.Expired(flags, overrides))
            try { await _session.ClearUnitTickOverrideAsync(gone); } catch (Exception ex) when (ex is not OperationCanceledException) { LeaLog.Write("Override clear failed: " + ex.GetType().Name); }
        UnitTickOverrides.Apply(flags, overrides.Where(o => _boxes.ContainsKey(o.UnitCode)), out var applied);
        _overridden = applied;
        foreach (var code in applied)
        {
            var box = _boxes[code];
            box.Checked = true;
            box.Text += UnitTickOverrides.Marker;
            box.Enabled = false;
        }
    }

    private Dictionary<string, bool> CurrentFlags()
    {
        var flags = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        foreach (var pair in _boxes)
            flags[pair.Key] = pair.Value.Checked;
        return flags;
    }

    /// <summary>Frank, 6 Dec 2026 11:16am: Teacher Home refreshes EXEMPLAR PROFILING ALERT! from these inputs when percentages load or a unit is ticked or unticked.</summary>
    internal event Action? AlertInputsChanged;

    internal (ProfilingSnapshot? Profiling, IReadOnlyDictionary<string, bool> Flags) AlertInputs() =>
        (_profiling, CurrentFlags());

    private void NotifyAlertInputs() => AlertInputsChanged?.Invoke();

    private void RefreshAlert()
    {
        var status = CompletionRules.Evaluate(CurrentFlags(), _qualification);
        _alert.Text = CompletionRules.AlertText(status, _qualification);
        // V3.2 UnitAlertLbl1 is always red, including "UEE30820 - Completed".
        _alert.ForeColor = Color.Red;
    }

    /// <summary>4.0.0 (Frank, 6 Dec 2026 1:25am): the bottom rows in 96 DPI design pixels, so they are zoomed with everything else.</summary>
    private readonly Dictionary<Control, Rectangle> _designBounds = [];

    /// <summary>Raised when a bottom row control gets a new design place. The inline host zooms it and keeps it for later refits.</summary>
    internal event Action<Control, Rectangle>? DesignBoundsChanged;

    /// <summary>For tests and the inline host: the design place of a bottom row control.</summary>
    internal Rectangle DesignBounds(Control c) => _designBounds.TryGetValue(c, out var r) ? r : c.Bounds;

    private void CaptureDesignBounds()
    {
        foreach (var c in new Control[] { _generate, _emailProfiling, _emailLea, _letterLabel, _letters, _openLetter, _browseLetter, _completion, _completionSent })
            _designBounds[c] = c.Bounds;
    }

    private void PlaceDesignX(Control c, int x, int width)
    {
        if (!_designBounds.TryGetValue(c, out var d)) return;
        d = new Rectangle(x, d.Y, width, d.Height);
        if (_designBounds[c] == d) return;
        _designBounds[c] = d;
        if (DesignBoundsChanged is { } sink) { sink(c, d); return; }
        // 4.0.0 (6 Dec 9:21am): the form is scaled by SrDpi (inside the page or on its own), so the place is written at its current scale.
        var k = SrDpi.ScaleOf(this);
        var (sx, sw) = DpiScaleTracker<Control>.Span(x, width, k);
        c.SetBounds(sx, c.Top, Math.Max(1, sw), c.Height);
    }

    /// <summary>4.0.0 round 2, and 6 Dec 2026: the shown letter buttons sit side by side, centred on the form, and the Letter row re-centres
    /// when Open existing letter is hidden. Works from the shown state, not Control.Visible (false until the form is on screen).</summary>
    private void ArrangeBottomRows(bool gen, bool prof, bool lea, bool letters, bool open, bool browse)
    {
        var a = BottomRowLayout.Actions(gen, prof, lea);
        if (a.TryGetValue("generate", out var g)) PlaceDesignX(_generate, g.X, g.Width);
        if (a.TryGetValue("profiling", out var p)) PlaceDesignX(_emailProfiling, p.X, p.Width);
        if (a.TryGetValue("lea", out var l)) PlaceDesignX(_emailLea, l.X, l.Width);
        var r = BottomRowLayout.LetterTools(letters, open, browse);
        if (r.TryGetValue("label", out var lb)) PlaceDesignX(_letterLabel, lb.X, lb.Width);
        if (r.TryGetValue("list", out var ls)) PlaceDesignX(_letters, ls.X, ls.Width);
        if (r.TryGetValue("open", out var o)) PlaceDesignX(_openLetter, o.X, o.Width);
        if (r.TryGetValue("browse", out var b)) PlaceDesignX(_browseLetter, b.X, b.Width);
        ArrangeApptrain();
    }

    /// <summary>4.0.0 (Frank, 6 Dec 2026 10:48am): Email Apptrain is on the page centre line; when the sent note shows, the two sit as one centred row.</summary>
    void ArrangeApptrain()
    {
        if (!_designBounds.ContainsKey(_completion)) return;
        const int bw = 300, sw = 400, gap = 10;
        if (_completionSent.Visible)
        {
            var left = StudentUnitsHeader.CentreLeft(bw + gap + sw);
            PlaceDesignX(_completion, left, bw);
            PlaceDesignX(_completionSent, left + bw + gap, sw);
        }
        else PlaceDesignX(_completion, StudentUnitsHeader.CentreLeft(bw), bw);
    }

    private void UpdateLeaUi()
    {
        var state = LeaGating.Evaluate(CurrentFlags(), _address.Text, _safe.Checked, _licensed.Checked, _profiling, _thresholds, _qualification);
        _gatingNote.Visible = state.GatingNotSetUp;
        _below85.Text = _thresholds.BelowSwpLetText;
        _below100.Text = _thresholds.BelowLepText;
        // 3.0.0 J and AQ: unauthorised users keep the unit ticks, percentages and below 85%/100% text only. Authorised users see every
        // control even when profiling is below the threshold.
        var c = LeaControls.For(state, _authority.Authorised, _letterOnly);
        LastControls = c;
        _addressLabel.Visible = _address.Visible = c.Address;
        _whichAssessment.Visible = _safe.Visible = c.WhichAssessment;
        _teacherLabel.Visible = _teachers.Visible = c.Teacher;
        _licensed.Visible = c.Licensed;
        var append = _licensed.Checked && !_safe.Checked && SelectedLetter is not null;   // 13 Dec 2026 (fix 2): with SWP/LET ticked too the letter is made new
        var gen = c.Generate || (c.Licensed && append);
        var letters = c.LetterTools && _earlier.Letters.Count > 0;
        var open = AtsLetterButtons.ShowOpen(c.LetterTools, _earlier.Letters.Count);
        var browse = AtsLetterButtons.ShowBrowse(c.LetterTools);
        _generate.Visible = _emailLea.Visible = gen;
        _emailProfiling.Visible = c.ProfilingEmail;
        ArrangeBottomRows(gen, c.ProfilingEmail, gen, letters, open, browse);
        _below85.Visible = c.Below85;
        _below100.Visible = c.Below100;
        _notAuthorised.Visible = c.NotAuthorisedNote;
        _earlierNote.Visible = c.LetterTools && _earlierNote.Text.Length > 0;
        _letterLabel.Visible = _letters.Visible = letters;
        // Open existing letter follows the Letter list: hide it when none was found. Browse stays so a letter can still be picked by hand.
        _openLetter.Visible = open;
        _browseLetter.Visible = browse;
    }

    /// <summary>4.0.0: no password. Owner, Managers and the authorised teacher confirm each change (Yes / Cancel). Everyone else sees the ticks
    /// read-only. Every change is logged in the Hub audit with the signed-in person's name.</summary>
    private void OnUnitClicked(CheckBox box)
    {
        if (_loading || _applying) return;
        if (!UnitTickRules.CanChange(_authority)) { MessageBox.Show(this, UnitTickRules.ReadOnlyTip, UnitTickRules.ConfirmTitle, MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
        var code = _boxes.FirstOrDefault(kv => ReferenceEquals(kv.Value, box)).Key ?? box.Text;
        var name = _profile is null ? "" : (_profile.GivenName + " " + _profile.FamilyName).Trim();
        if (MessageBox.Show(this, UnitTickRules.Confirm(code, StudentId.Normalize(_studentId), name, !box.Checked), UnitTickRules.ConfirmTitle, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        _applying = true;
        try { box.Checked = !box.Checked; }
        finally { _applying = false; }
        var who = _authority.Me?.Name is { Length: > 0 } n ? n : "Signed-in user";
        if (_session.Host.ActivityAudit is { } audit) _ = audit(UnitTickRules.AuditLine(who, code, StudentId.Normalize(_studentId), box.Checked));
    }

    /// <summary>4.0.0: read-only ticks for people who can't change them, with the hover note.</summary>
    private void ApplyTickAccess()
    {
        var can = UnitTickRules.CanChange(_authority);
        foreach (var b in _boxes.Values) { b.Cursor = can ? Cursors.Hand : Cursors.Default; _tickTips.SetToolTip(b, can ? "" : UnitTickRules.ReadOnlyTip); }
    }
    private readonly ToolTip _tickTips = new();

    private async Task OnUnitToggledAsync(string code, CheckBox box)
    {
        if (_loading || !_applying) return;

        try
        {
            if (!Qualifications.IsFixedColumn(code))
            {
                // test18: units of other qualifications are stored in SAR_StudentUnitFlags.
                await StudentUnitFlagsStore.SetAsync(_session.Store, _studentId, code, box.Checked);
                RefreshAlert();
                UpdateLeaUi();
                NotifyAlertInputs();
                return;
            }
            var items = await _session.Store.GetItemsAsync(SharePointSchema.StudentLogs);
            var row = items.FirstOrDefault(r => StudentId.Normalize(r.TryGetValue("Student ID", out var v) ? v?.ToString() : "") == StudentId.Normalize(_studentId));
            var fields = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
            {
                [code] = box.Checked ? 1 : 0
            };
            if (row is not null && row.TryGetValue("ID", out var id) && id is not null)
            {
                await _session.Store.UpdateItemFieldsAsync(SharePointSchema.StudentLogs, id, fields);
            }
            else
            {
                var created = FrankTestStudent.StudentIdValue == StudentId.Normalize(_studentId)
                    ? FrankTestStudent.CreateStudentLogsRow()
                    : new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
                    {
                        ["Title"] = StudentId.Normalize(_studentId),
                        ["Student ID"] = StudentId.Normalize(_studentId)
                    };
                created[code] = box.Checked ? 1 : 0;
                await _session.Store.AddItemsAsync(SharePointSchema.StudentLogs, new[] { created });
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "The unit flag could not be saved: " + ex.Message, "Student Units", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        RefreshAlert();
        UpdateLeaUi();
        NotifyAlertInputs();
    }

    private static Label ScoreLabel() => new()
    {
        AutoSize = false,
        Width = 42,
        Height = 22,
        Text = "N/A",
        TextAlign = ContentAlignment.MiddleCenter,
        BorderStyle = BorderStyle.FixedSingle,
        Margin = new Padding(1, 2, 1, 2)
    };

    private void PaintProfilingScores()
    {
        foreach (var code in _experience.Keys)
        {
            UnitProfilingScores? scores = null;
            _profiling?.Units.TryGetValue(code, out scores);
            _experience[code].Text = FormatScore(scores?.Experience);
            _demonstration[code].Text = FormatScore(scores?.Demonstration);
        }
    }

    private static string FormatScore(double? value) =>
        value.HasValue ? ExemplarUnitProgressParser.WholePercent(value.Value).ToString() + "%" : "N/A";

    private async void RefreshProfiling() => await RefreshProfilingAsync(quiet: false);

    private async Task RefreshProfilingAsync(bool quiet)
    {
        // 1.1.0: the same profiling load as the Authority to Sit pre-check (AuthorityToSitPrecheck.LoadProfilingAsync).
        // The SAMPLE applications pass their own fictional profiling so the window and the page agree. Nothing is read from Exemplar for them.
        var (snapshot, detail, configured) = _options?.Profiling is { } sample
            ? sample()
            : await AuthorityToSitPrecheck.LoadProfilingAsync(_session.Store, _session.Settings, _qualification, _profile, _studentId, _boxes.Keys);
        // 3.0.0 AQ: letter-only mode with no Exemplar data: every unit at 100% with the verify note. With Exemplar data it loads as normal.
        if (_letterOnly && (snapshot is null || !configured))
        {
            ApplyLetterOnlyProfiling(null);
            PaintProfilingScores();
            UpdateLeaUi();
            NotifyAlertInputs();
            _ = _session.ProfilingReloadedAsync();
            return;
        }
        if (!configured)
        {
            _profiling = null;
            _profilingLabel.Text = LeaGating.ApiUnavailableText;
            _profilingLabel.ForeColor = UiTheme.Warn;
            PaintProfilingScores();
            UpdateLeaUi();
            NotifyAlertInputs();
            if (!quiet)
            {
                MessageBox.Show(
                    this,
                    LeaGating.ApiUnavailableText + " Enter the API token in Settings to load Experience and Demonstration percentages.",
                    "Refresh Profiling",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            _ = _session.ProfilingReloadedAsync();
            return;
        }

        if (snapshot is null)
        {
            _profiling = null;
            _profilingLabel.Text = detail;
            _profilingLabel.ForeColor = UiTheme.Warn;
        }
        else
        {
            _profiling = snapshot;
            _profilingLabel.Text = "Profiling percentages loaded.";
            _profilingLabel.ForeColor = Color.DarkGreen;
        }
        PaintProfilingScores();
        UpdateLeaUi();
        NotifyAlertInputs();
        _ = _session.ProfilingReloadedAsync();
    }

    private async Task GenerateLeaAsync(bool email)
    {
        if (_leaBusy) return;

        var state = LeaGating.Evaluate(CurrentFlags(), _address.Text, _safe.Checked, _licensed.Checked, _profiling, _thresholds, _qualification);
        if (state.GatingNotSetUp)
        {
            MessageBox.Show(this, Qualifications.NoGatingMessage, "Authority to Sit", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        // 3.0.0 J: checked again here, not only by hiding the buttons. Read fresh so a tick removed since the window opened applies.
        _authority = SafeAuthority();
        if (!_authority.Authorised)
        {
            MessageBox.Show(this, AtsAuthority.NotAuthorisedText, "Authority to Sit", MessageBoxButtons.OK, MessageBoxIcon.Information);
            UpdateLeaUi();
            return;
        }
        // 3.0.0 AQ: Licensed (LEP) ticked with an earlier letter selected adds the sign-off to that letter.
        // 13 Dec 2026 (fix 2): only when Licensed is the one assessment ticked. With SWP/LET ticked as well a complete new letter is made from the form (new address included),
        // never the Licensed sign-off stamped again onto the earlier letter.
        var earlier = _licensed.Checked && !_safe.Checked ? SelectedLetter : null;
        var controls = LeaControls.For(state, true, _letterOnly);
        if (earlier is null && !controls.Generate)
        {
            MessageBox.Show(this, "Complete the unit ticks, address and assessment tick first.", "Authority to Sit", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (_teachers.SelectedItem is null || string.IsNullOrWhiteSpace(_teachers.Text))
        {
            MessageBox.Show(this, "Select an authorised teacher first.", "Authority to Sit", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (_authority.GenerateProblem(_teachers.Text) is { } why)
        {
            MessageBox.Show(this, why, "Authority to Sit", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        var signer = _authority.SignerNamed(_teachers.Text)!;

        // 3.0.0 J: the signer's saved signature is used unless you browse to another image.
        string? signaturePath = null;
        byte[]? savedSignature = null;
        if (_safe.Checked || _licensed.Checked)
        {
            var useSaved = signer.Signature is { Length: > 0 } &&
                MessageBox.Show(this, "Use the saved signature for " + signer.Name + "? Choose No to browse to another image.", "Authority to Sit", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;
            if (useSaved) savedSignature = signer.Signature;
            else
            {
                using var dialog = new OpenFileDialog
                {
                    Title = "Select signature image (used for Signature and Signature_2)",
                    Filter = "Image Files|*.png;*.jpg;*.jpeg;*.bmp;*.gif|All Files|*.*"
                };
                if (dialog.ShowDialog(this) == DialogResult.OK)
                    signaturePath = dialog.FileName;
            }
        }

        _leaBusy = true;
        _leaUi.Begin();
        ApplyLeaBusyState();
        var previousCursor = Cursor;
        Cursor = Cursors.WaitCursor;
        UseWaitCursor = true;
        try
        {
            using var cts = new CancellationTokenSource(LeaOutputPaths.OverallTimeout);
            LeaLog.Write(email ? "Email Authority to Sit started." : "Generate Authority to Sit started.");

            // 3.0.0 I: the LEA folder set in Settings is honoured. If it can't be reached the letter goes to AppData, the message names both
            // folders, and the letter is queued to move to the LEA folder automatically. The email always uses the copy that was saved.
            var resolved = await LeaOutputPaths.ResolveForLetterAsync(_session.Settings, cts.Token);

            var given = _profile?.GivenName ?? "";
            var family = _profile?.FamilyName ?? "";
            string path;
            if (earlier is not null)
            {
                (path, resolved) = await AppendToEarlierAsync(earlier, resolved, signer, signaturePath, savedSignature, cts.Token);
                LeaLog.Write("LEA sign-off added to the earlier letter.");
                TrainingHooks.Fire(TrainingHook.SrAppendLep);   // 3.0.0 AQ (Demo mode only)
            }
            else
            {
                var fileName = LeaPdfGenerator.SuggestedFileName(_studentId, given, family, DateTime.Today);
                path = await LeaPdfGenerator.FillAsync(new LeaPdfRequest
                {
                    FullName = (given + " " + family).Trim(),
                    Address = _address.Text,
                    Email = _profile?.PersonalEmail ?? "",
                    Telephone = _profile?.Mobile ?? "",
                    Epsilon = _profile?.ApprenticeshipClientId ?? "",
                    TeacherName = signer.Name,
                    SafeAssessment = _safe.Checked,
                    LicensedAssessment = _licensed.Checked,
                    Date = DateTime.Today,
                    OutputDirectory = resolved.Path,
                    FileName = fileName,
                    SignatureImagePath = signaturePath,
                    SignatureImage = savedSignature,
                    OpenGeneratedPdf = false,
                    OpenArchiveFolder = false
                }, LeaOutputPaths.FillTimeout, cts.Token);
                LeaLog.Write("LEA PDF generated.");
            }
            LeaMoveQueue.QueueIfFallback(resolved, _session.Settings, path, _studentId);
            TrainingHooks.Fire(TrainingHook.SrMakeLea);   // 3.0.0 item 14
            // 1.1.0: Authority to Sit applications marks the application Done (and audits it) when a PDF is produced.
            if (_options?.LeaProduced is { } produced)
                try { await produced(path, email); } catch (Exception ex) when (ex is not OperationCanceledException) { LeaLog.Write("Marking the application Done failed: " + ex.GetType().Name); }

            // The shared copy (SharePoint library or SQL Server) is updated whichever folder the letter went to.
            var published = await LeaPublisher.PublishAsync(
                _session.Store,
                _session.Settings.OfflineTestMode,
                path,
                _session.Settings.LeaSharePointFolder,
                LeaPublisher.UploadTimeout,
                cts.Token);
            await RecordLetterAsync(path, published, signer, earlier is not null, email);

            var lead = earlier is not null ? "The Licensed sign-off was added to the earlier Authority to Sit letter." + Environment.NewLine + Environment.NewLine : "";
            if (!email)
            {
                var openedPdf = TryOpenFile(path);
                var message = lead + LeaPublisher.Describe(published, resolved);
                if (!openedPdf)
                    message += Environment.NewLine + Environment.NewLine + "A PDF viewer could not be opened. Microsoft Word is not required — this app fills a PDF template.";
                MessageBox.Show(this, message, "Authority to Sit", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var kind = LeaEmailTemplates.Choose(_safe.Checked, _licensed.Checked);
            LeaEmailTemplate template;
            try
            {
                template = await LeaEmailTemplateStore.LoadAsync(_session.Store, kind, cts.Token);
            }
            catch
            {
                template = LeaEmailTemplates.Default(kind);
            }
            var values = new LeaEmailValues
            {
                GivenName = given,
                FamilyName = family,
                StudentId = _studentId,
                TeacherName = signer.Name,
                Assessment = LeaEmailTemplates.AssessmentLabel(_safe.Checked, _licensed.Checked),
                Date = DateTime.Today,
                Extra = _options?.BookingValues,
            };
            var subject = LeaEmailTemplates.Apply(template.Subject, values);
            var body = LeaEmailTemplates.Apply(template.HtmlBody, values);
            await DisplayLeaMailAsync(subject, body, path, cts.Token, template.Cc);
            if ((published.UsedLocalFallback && !string.IsNullOrWhiteSpace(published.Reason)) || resolved.UsedFallback || earlier is not null)
                MessageBox.Show(this, lead + LeaPublisher.Describe(published, resolved), "Authority to Sit", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex) when (ex is TimeoutException or OperationCanceledException)
        {
            LeaLog.Write("Authority to Sit timed out.");
            MessageBox.Show(this,
                "The Authority to Sit letter did not finish in time. The output folder may be a network drive that is disconnected or slow, or the PDF step took too long." + Environment.NewLine + Environment.NewLine +
                "In Offline test mode the letter is saved under %APPDATA%\\VUSR-SharePoint\\LEA Authorisation Forms. You can also set the folder in Settings.",
                "Authority to Sit", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            LeaLog.Write("Authority to Sit failed: " + ex.GetType().Name);
            MessageBox.Show(this, "The LEA form could not be generated: " + LeaLog.Sanitize(ex.Message), "Authority to Sit", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        finally
        {
            RestoreLeaInteraction(previousCursor);
        }
    }

    private async Task EmailProfilingCorrespondenceAsync()
    {
        if (_leaBusy) return;
        // 3.0.0 J (Frank, 21 Nov 2026 7:02pm): authorised signers, the Owner and Managers only, checked here as well as hiding the button.
        _authority = SafeAuthority();
        if (_authority.EmailProfilingProblem() is { } notAllowed)
        {
            MessageBox.Show(this, notAllowed, "Email Profiling Correspondence", MessageBoxButtons.OK, MessageBoxIcon.Information);
            UpdateLeaUi();
            return;
        }
        // 4.0.0 (approved 7:45pm): a student whose profiling exception is in force gets no Profiling Correspondence until the review date passes.
        try
        {
            var (_, inForce, _) = await new ProfilingAttentionStore(_session.Store).LoadForTeachersAsync(DateOnly.FromDateTime(DateTime.Now));
            if (ProfilingExceptions.IsExcepted(inForce, _studentId))
            {
                MessageBox.Show(this, ProfilingExceptions.EmailBlockedText, "Email Profiling Correspondence", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }
        catch (Exception ex) when (ex is not OperationCanceledException) { LeaLog.Write("Profiling exceptions not read: " + ex.GetType().Name); }
        _leaBusy = true;
        _leaUi.Begin();
        ApplyLeaBusyState();
        var previousCursor = Cursor;
        Cursor = Cursors.WaitCursor;
        UseWaitCursor = true;
        try
        {
            using var cts = new CancellationTokenSource(LeaOutputPaths.OverallTimeout);
            // 4.0.0 Profiling attention: the same compose as the bulk Create emails (ProfilingCorrespondenceCompose), so both make the same email.
            var (template, unitSettings) = await ProfilingCorrespondenceCompose.LoadAsync(_session.Store, _qualification, cts.Token);
            var (subject, html) = ProfilingCorrespondenceCompose.Compose(template, unitSettings, _qualification, _profiling,
                _profile?.GivenName ?? "", _profile?.FamilyName ?? "", _studentId, _teachers.Text, DateTime.Today);
            await DisplayLeaMailAsync(subject, html, attachment: null, cts.Token);
        }
        catch (Exception ex) when (ex is TimeoutException or OperationCanceledException)
        {
            LeaLog.Write("Profiling correspondence timed out.");
            MessageBox.Show(this, "Creating the Outlook draft did not finish in time.", "Email Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        catch (MailUnavailableException ex)
        {
            MessageBox.Show(this, ex.Message, "Outlook", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            LeaLog.Write("Profiling correspondence failed: " + ex.GetType().Name);
            MessageBox.Show(this, "Unable to create Outlook email draft: " + LeaLog.Sanitize(ex.Message), "Email Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            RestoreLeaInteraction(previousCursor);
        }
    }

    private async Task DisplayLeaMailAsync(string subject, string htmlBody, string? attachment, CancellationToken cancellationToken, string? extraCc = null)
    {
        try
        {
            EmailSignatureChoice? signature = null;
            try
            {
                var load = EmailSignature.LoadChoiceAsync(_session.Store, _session.Settings, AppVersion.Current, cancellationToken);
                var finished = await Task.WhenAny(load, Task.Delay(LeaOutputPaths.SignatureLoadTimeout, cancellationToken));
                if (finished == load)
                    signature = await load;
                else
                    LeaLog.Write("Email signature load timed out; continuing without a stored signature.");
            }
            catch (Exception ex) when (ex is TimeoutException or OperationCanceledException)
            {
                LeaLog.Write("Email signature load timed out; continuing without a stored signature.");
            }

            var applied = EmailSignature.Apply(htmlBody, signature);
            var html = applied.Html;
            string? adminCc = null;
            try { adminCc = (await EmailDirectory.LoadAddressesAsync(_session.Store, cancellationToken)).AdminCc; }
            catch { /* routing CC is optional */ }
            var (to, cc) = LeaMail.Recipients(_profile, extraCc, adminCc);

            var draft = new MailDraft
            {
                To = to,
                Cc = cc,
                Subject = subject,
                HtmlBody = html,
                AttachmentPaths = string.IsNullOrWhiteSpace(attachment) ? Array.Empty<string>() : new[] { attachment },
                PreserveOutlookDefaultSignature = applied.PreserveOutlookDefault
            };
            var delivered = MailDispatch.DeliverOne(_mail, draft, _session.Install, _session.IsTestMode);
            if (delivered.Outcome == MailDispatchOutcome.Failed)
            {
                MessageBox.Show(this, delivered.Error ?? "The email could not be sent or opened as a draft.", "Outlook", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                LeaLog.Write("Outlook delivery failed for LEA or profiling draft.");
            }
            else if (delivered.Outcome == MailDispatchOutcome.FailedThenDisplayed)
            {
                MessageBox.Show(this, "The email could not be sent and was opened as a draft instead.", "Outlook", MessageBoxButtons.OK, MessageBoxIcon.Information);
                LeaLog.Write("Outlook send failed; draft opened for LEA or profiling.");
            }
            else if (delivered.Outcome == MailDispatchOutcome.Sent)
            {
                MessageBox.Show(this, "Sent 1 email.", "Notice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                LeaLog.Write("Outlook send called for LEA or profiling draft.");
            }
            else
                LeaLog.Write("Outlook display called for LEA or profiling draft.");
        }
        catch (MailUnavailableException ex)
        {
            MessageBox.Show(this, ex.Message, "Outlook", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "Unable to create Outlook email draft: " + LeaLog.Sanitize(ex.Message), "Email Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void RestoreLeaInteraction(Cursor? previousCursor)
    {
        _leaBusy = false;
        _leaUi.Restore();
        UseWaitCursor = false;
        Cursor = previousCursor ?? Cursors.Default;
        ApplyLeaBusyState();
        try { UpdateLeaUi(); }
        catch { /* visibility rules must not leave buttons disabled */ }
    }

    private void ApplyLeaBusyState()
    {
        _generate.Enabled = _leaUi.GenerateEnabled;
        _emailLea.Enabled = _leaUi.EmailAuthorityEnabled;
        _emailProfiling.Enabled = _leaUi.EmailProfilingEnabled;
    }

    private static bool TryOpenFile(string path)
    {
        try
        {
            Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
            return true;
        }
        catch
        {
            // Opening a PDF viewer is best-effort (the file has already been saved).
            return false;
        }
    }

    private static void TryOpenFolder(string path)
    {
        try
        {
            if (Directory.Exists(path))
                Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
        }
        catch
        {
            // Opening Explorer is best-effort.
        }
    }
}

/// <summary>1.1.0: how Authority to Sit applications opens the Student units window. Null everywhere else (1.0.0 behaviour).</summary>
public sealed class StudentUnitsOptions
{
    /// <summary>The assessment applied for, ticked when the window opens.</summary>
    public AtsAssessment Assessment { get; init; }
    /// <summary>False runs Download PDF (Generate Authority to Sit), true runs Email PDF (Email Authority to Sit) once the window has loaded.</summary>
    public bool? AutoStartEmail { get; init; }
    /// <summary>Called with the PDF path after the PDF is produced (and whether it is being emailed).</summary>
    public Func<string, bool, Task>? LeaProduced { get; init; }
    /// <summary>SAMPLE only: fictional profiling instead of Exemplar.</summary>
    public Func<(ProfilingSnapshot? Snapshot, string Detail, bool Configured)>? Profiling { get; init; }
    /// <summary>1.1.1: booking placeholder values from the Authority to Sit application, for the email ({BookingStudentId} and so on).</summary>
    public IReadOnlyDictionary<string, string>? BookingValues { get; init; }
    /// <summary>3.0.0 AQ: the earlier letters already found by the main page search (a former student). Opens in letter-only mode when there is no unit data.</summary>
    public EarlierLetterResult? Earlier { get; init; }
}
