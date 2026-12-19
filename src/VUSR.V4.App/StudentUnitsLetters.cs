using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>3.0.0 J and AQ: authorised signers, the earlier letter (find, open, browse, pick) and letter-only mode on Student units.</summary>
internal sealed partial class StudentUnitsForm
{
    private AtsAuthority _authority = AtsAuthority.None;
    private bool _letterOnly;
    private EarlierLetterResult _earlier = EarlierLetterResult.Empty;
    private Task? _earlierSearch;
    private readonly Label _notAuthorised = new() { Text = AtsAuthority.NotAuthorisedText };
    private readonly Label _earlierNote = new();
    private readonly Label _letterLabel = new() { Text = "Letter:" };
    private readonly ComboBox _letters = new() { DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly Button _openLetter = new() { Text = "Open existing letter" };
    private readonly Button _browseLetter = new() { Text = "Browse to existing letter" };
    public const int LetterRowsHeight = 76;

    /// <summary>For tests: the visible state of the letter controls.</summary>
    internal LeaControls? LastControls { get; private set; }
    internal EarlierLetterResult Earlier => _earlier;
    internal bool LetterOnly => _letterOnly;

    private void BuildLetterTools(List<Control> added, int top)
    {
        _notAuthorised.ForeColor = UiTheme.Accent;
        _notAuthorised.TextAlign = ContentAlignment.MiddleCenter;
        Place(_notAuthorised, StudentUnitsHeader.CentreLeft(907), top, 907, 23);
        _notAuthorised.Visible = false;
        _earlierNote.ForeColor = UiTheme.Accent;
        _earlierNote.TextAlign = ContentAlignment.MiddleCenter;
        Place(_earlierNote, StudentUnitsHeader.CentreLeft(1160), top, 1160, 36);
        _earlierNote.Visible = false;
        _letterLabel.TextAlign = ContentAlignment.MiddleRight;
        Place(_letterLabel, 120, top + 42, 70, 23);
        Place(_letters, 195, top + 42, 470, 23);
        Standard(_openLetter);
        Place(_openLetter, 675, top + 40, 170, 27);
        Standard(_browseLetter);
        Place(_browseLetter, 855, top + 40, 190, 27);
        foreach (var c in new Control[] { _letterLabel, _letters, _openLetter, _browseLetter }) c.Visible = false;
        _openLetter.Click += (_, _) => OpenSelectedLetter();
        _browseLetter.Click += (_, _) => BrowseToLetter();
        _letters.SelectedIndexChanged += (_, _) => UpdateLeaUi();
        added.AddRange(new Control[] { _notAuthorised, _earlierNote, _letterLabel, _letters, _openLetter, _browseLetter });
    }

    private AtsAuthority SafeAuthority()
    {
        try { return _session.Host.AtsAuthority() ?? AtsAuthority.None; }
        catch (Exception ex) { LeaLog.Write("Authority to Sit signers could not be read: " + ex.GetType().Name); return AtsAuthority.None; }
    }

    /// <summary>J: the Authorised teacher box. A ticked person: their own name only. Owner and Managers: authorised signers only.</summary>
    private void FillSigners()
    {
        _teachers.Items.Clear();
        foreach (var s in _authority.Choices()) _teachers.Items.Add(s.Name);
        // 19 Dec 2026: pre-select the signed-in person only when they are a ticked Authorised Teacher; otherwise the first one (blank if none).
        var mine = _authority.Me?.Name ?? "";
        var pick = -1;
        for (var i = 0; i < _teachers.Items.Count; i++)
            if (mine.Length > 0 && string.Equals(_teachers.Items[i]?.ToString()?.Trim(), mine.Trim(), StringComparison.OrdinalIgnoreCase)) { pick = i; break; }
        if (pick < 0 && _teachers.Items.Count > 0) pick = 0;
        _teachers.SelectedIndex = pick;
        _teachers.Enabled = _authority.CanPickAny && _teachers.Items.Count > 1;
    }

    /// <summary>AQ: authorised users only, in the background with the existing timeouts. An unauthorised user makes no lookup at all.</summary>
    private void StartEarlierLetterSearch()
    {
        if (!_authority.Authorised) return;
        if (_options?.Earlier is { } given) { ShowEarlier(given); return; }
        _earlierNote.Text = "Looking for an earlier Authority to Sit letter…";
        _earlierSearch = SearchEarlierAsync();
    }

    private async Task SearchEarlierAsync()
    {
        EarlierLetterResult found;
        try { found = await Task.Run(() => _session.FindEarlierLettersAsync(_studentId)); }
        catch (Exception ex) { LeaLog.Write("Earlier letter search failed: " + ex.GetType().Name); found = EarlierLetterResult.Empty; }
        if (IsDisposed) return;
        if (InvokeRequired) BeginInvoke(() => ShowEarlier(found)); else ShowEarlier(found);
    }

    private void ShowEarlier(EarlierLetterResult found)
    {
        _earlier = found;
        _letters.Items.Clear();
        for (var i = 0; i < found.Letters.Count; i++)
            _letters.Items.Add(found.Letters[i].Display + (i == 0 && found.Letters.Count > 1 ? ", newest" : ""));
        if (_letters.Items.Count > 0) _letters.SelectedIndex = 0;
        if (_letterOnly && _profile is { GivenName.Length: 0, FamilyName.Length: 0 }) EnterLetterOnly();
        _earlierNote.Text = found.Found ? found.Note() : found.LeaFolderUnavailable ? EarlierLetters.LeaFolderDownText(found.LeaFolder) : "No earlier Authority to Sit letter was found. Generating makes a new letter.";
        UpdateLeaUi();
    }

    internal EarlierLetter? SelectedLetter => _letters.SelectedIndex >= 0 && _letters.SelectedIndex < _earlier.Letters.Count ? _earlier.Letters[_letters.SelectedIndex] : null;

    private void OpenSelectedLetter()
    {
        if (!_authority.Authorised) return;
        if (SelectedLetter is not { } l) { MessageBox.Show(this, "No earlier letter is selected. Use Browse to existing letter.", "Authority to Sit", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
        if (l.Source == EarlierLetterSource.SharedCopy) { MessageBox.Show(this, "That letter is only in the shared copy (" + l.Path + "). Generating will add the sign-off to it.", "Authority to Sit", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
        if (!TryOpenFile(l.Path)) MessageBox.Show(this, "The letter could not be opened: " + l.Path, "Authority to Sit", MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }

    /// <summary>AQ: pick a letter with a non-standard name. It is added to the list and selected.</summary>
    private void BrowseToLetter()
    {
        if (!_authority.Authorised) return;
        using var dialog = new OpenFileDialog { Title = "Browse to the earlier Authority to Sit letter", Filter = "PDF files|*.pdf|All Files|*.*" };
        try { var folder = LeaOutputPaths.ConfiguredOrDefault(_session.Settings.LeaOutputPath); if (!_earlier.LeaFolderUnavailable) dialog.InitialDirectory = folder; } catch { /* the default folder is optional */ }
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        UseBrowsed(dialog.FileName);
    }

    internal void UseBrowsed(string path)
    {
        var letter = EarlierLetters.Describe(LeaDiskFiles.Instance, path, EarlierLetterSource.Browsed);
        var list = new List<EarlierLetter> { letter };
        list.AddRange(_earlier.Letters.Where(l => !string.Equals(l.Path, path, StringComparison.OrdinalIgnoreCase)));
        ShowEarlier(_earlier with { Letters = list });
        _letters.SelectedIndex = 0;
    }

    /// <summary>AQ letter-only mode: name and ID from the ATS record or file name, every unit ticked (display only, never saved).</summary>
    private void EnterLetterOnly()
    {
        _letterOnly = true;
        var (given, family) = _profile is { } p && (p.GivenName.Length > 0 || p.FamilyName.Length > 0) ? (p.GivenName, p.FamilyName) : LetterOnlyMode.Name(_options?.Earlier ?? _earlier);
        _profile ??= new StudentProfile { StudentId = StudentId.Normalize(_studentId), GivenName = given, FamilyName = family };
        if (_profile.GivenName.Length == 0 && _profile.FamilyName.Length == 0 && (given.Length > 0 || family.Length > 0))
            _profile = new StudentProfile { StudentId = _profile.StudentId, GivenName = given, FamilyName = family, PersonalEmail = _profile.PersonalEmail, Address = _profile.Address, Mobile = _profile.Mobile, ApprenticeshipClientId = _profile.ApprenticeshipClientId };
        _student.Text = StudentId.Normalize(_studentId) + " - " + (given + " " + family).Trim() + " (" + LetterOnlyMode.ModeText + ")";
        foreach (var pair in _boxes) { pair.Value.Checked = true; pair.Value.Enabled = false; }
    }

    /// <summary>AQ: letter-only mode with no Exemplar data shows 100% for every unit with the verify note.</summary>
    private bool ApplyLetterOnlyProfiling(ProfilingSnapshot? snapshot)
    {
        if (!_letterOnly || snapshot is not null) return false;
        _profiling = LetterOnlyMode.AllFull(_boxes.Keys);
        _profilingLabel.Text = LetterOnlyMode.VerifyText;
        _profilingLabel.ForeColor = Color.Red;
        _profilingLabel.Font = new Font(_profilingLabel.Font, FontStyle.Bold);
        return true;
    }

    /// <summary>AQ: reads the earlier letter (its folder, else the shared copy), adds the Licensed sign-off and saves it under the same name.</summary>
    private async Task<(string Path, LeaOutputResolution Where)> AppendToEarlierAsync(EarlierLetter earlier, LeaOutputResolution forNew, AtsSigner signer,
        string? signaturePath, byte[]? savedSignature, CancellationToken ct)
    {
        var sharedCopy = _earlier.Record is { SharedFolder.Length: > 0, FileName.Length: > 0 } r ? r.SharedFolder + "/" + r.FileName : null;
        var (bytes, where) = await LeaAppendSource.PrepareAsync(earlier, forNew, _session.Settings, _session.Store, sharedCopy, null, ct);
        var path = await LeaAppend.AppendAsync(new LeaAppendRequest
        {
            Existing = bytes,
            OutputDirectory = where.Path,
            FileName = earlier.FileName,
            TeacherName = signer.Name,
            Date = DateTime.Today,
            SignatureImagePath = signaturePath,
            SignatureImage = savedSignature,
            Address = _address.Text,   // 13 Dec 2026 (fix 2): the Insert Students Address box updates the earlier letter's address
        }, LeaOutputPaths.FillTimeout, ct);
        return (path, where);
    }

    /// <summary>J and AQ: tells the Hub who made the letter and whose name it was signed under (audit and the ATS record).</summary>
    private async Task RecordLetterAsync(string path, LeaPublishResult published, AtsSigner signer, bool appended, bool emailed)
    {
        if (_session.Host.AtsLetterMade is not { } made) return;
        try
        {
            await made(new AtsLetterMade(StudentId.Normalize(_studentId), _profile?.GivenName ?? "", _profile?.FamilyName ?? "", path,
                published.UploadedToSharePoint ? published.FolderName : "", signer.Name,
                LeaEmailTemplates.AssessmentLabel(_safe.Checked, _licensed.Checked), appended, emailed));
        }
        catch (Exception ex) when (ex is not OperationCanceledException) { LeaLog.Write("The Authority to Sit record could not be saved: " + ex.GetType().Name); }
    }
}
