namespace VUSR.SharePoint.Core;

/// <summary>3.0.0 J: one person who may sign Authority to Sit letters. Signature is an optional saved image (PNG or JPEG bytes).</summary>
public sealed record AtsSigner(string Upn, string Name, string Email = "", byte[]? Signature = null);

/// <summary>3.0.0 J (Frank, 19 and 21 Nov 2026): who may generate, email and sign Authority to Sit letters and Email Profiling Correspondence.
/// Authorised signers (the Edit user tick) plus the Owner and Managers. A ticked person signs under their own name only. The Owner and
/// Managers may sign under their own name or pick another authorised signer. Built by the Hub from its users, checked in the UI and again
/// when a letter or email is made.</summary>
public sealed class AtsAuthority
{
    public const string NotAuthorisedText = "Only authorised teachers can generate Authority to Sit letters.";
    public const string NotAuthorisedEmailText = "Only authorised teachers can email profiling correspondence.";
    public const string SignerNotAllowedText = "That name is not an authorised signer. Pick an authorised signer.";

    /// <summary>The signed-in person may generate, email and sign.</summary>
    public bool Authorised { get; init; }
    /// <summary>Owner or Manager: may sign on behalf of any authorised signer.</summary>
    public bool CanPickAny { get; init; }
    /// <summary>The signed-in person (their own signer row when authorised).</summary>
    public AtsSigner? Me { get; init; }
    /// <summary>Every authorised signer (Owner and Managers included).</summary>
    public IReadOnlyList<AtsSigner> Signers { get; init; } = [];

    public static AtsAuthority None { get; } = new();

    /// <summary>The names the Authorised teacher box offers. A ticked person: only their own. Owner and Managers: every authorised signer,
    /// their own name first. Not authorised: none.</summary>
    public IReadOnlyList<AtsSigner> Choices()
    {
        if (!Authorised || Me is null) return [];
        // 19 Dec 2026: only the authorised signers (teachers ticked Authorised Teacher), never the signed-in login name itself.
        if (!CanPickAny) return Signers.Where(s => string.Equals(s.Name, Me.Name, StringComparison.OrdinalIgnoreCase)).ToList();
        return Signers.Where(s => !string.IsNullOrWhiteSpace(s.Name)).OrderBy(s => s.Name, StringComparer.OrdinalIgnoreCase).ToList();
    }

    /// <summary>Checked when a letter is made (not only in the UI). Null when allowed, else the reason.</summary>
    public string? GenerateProblem(string? signerName)
    {
        if (!Authorised || Me is null) return NotAuthorisedText;
        if (string.IsNullOrWhiteSpace(signerName)) return SignerNotAllowedText;
        return Choices().Any(s => string.Equals(s.Name, signerName.Trim(), StringComparison.OrdinalIgnoreCase)) ? null : SignerNotAllowedText;
    }

    public string? EmailProfilingProblem() => Authorised && Me is not null ? null : NotAuthorisedEmailText;

    public AtsSigner? SignerNamed(string? name) =>
        Choices().FirstOrDefault(s => string.Equals(s.Name, (name ?? "").Trim(), StringComparison.OrdinalIgnoreCase));
}

/// <summary>3.0.0 J and AQ: what the Student units window shows. Unauthorised users keep the unit ticks, profiling percentages and the
/// below 85% and below 100% text only. Authorised users see every control even when profiling is below the threshold, so it can be checked
/// by hand.</summary>
public sealed record LeaControls(bool Address, bool WhichAssessment, bool Licensed, bool Teacher, bool Generate, bool ProfilingEmail,
    bool Below85, bool Below100, bool NotAuthorisedNote, bool LetterTools)
{
    public static LeaControls For(LeaUiState s, bool authorised, bool letterOnly = false)
    {
        if (s.GatingNotSetUp) return new(false, false, false, false, false, false, false, false, false, false);
        if (!authorised)
            return new(false, false, false, false, false, false, s.ShowBelow85Label, s.ShowBelow100Label,
                NotAuthorisedNote: s.AddressUnitsDone || s.BlockedByProfiling, LetterTools: false);
        var address = s.AddressUnitsDone || letterOnly;
        return new(address, address, s.LicensedEligible || letterOnly, address, s.GenerateReady, s.BlockedByProfiling,
            s.ShowBelow85Label, s.ShowBelow100Label, false, LetterTools: address);
    }
}

/// <summary>3.0.0 J and AQ: a letter made or signed off on Student units, passed to the Hub for the audit and the ATS record.</summary>
public sealed record AtsLetterMade(string StudentId, string GivenName, string FamilyName, string Path, string SharedFolder, string SignedBy,
    string Assessment, bool Appended, bool Emailed);

/// <summary>3.0.0 AQ (Frank, 21 Nov 2026 7:25pm): the main page Search Student ID. With no student found the usual message shows. For an
/// authorised user with an earlier letter or ATS record for that ID it also says so, and Check Students Units opens Student units.</summary>
public static class FormerStudentSearch
{
    public const string NotFoundText = "No student was found with that Student ID.";
    public const string LetterFoundText = "An earlier Authority to Sit letter was found for this student ID. Use Check Students Units to open it.";

    public static string Message(EarlierLetterResult found) =>
        found.Found ? NotFoundText + Environment.NewLine + Environment.NewLine + LetterFoundText + (found.LeaFolderUnavailable ? " " + EarlierLetters.LeaFolderDownText(found.LeaFolder) : "")
        : found.LeaFolderUnavailable ? NotFoundText + " " + EarlierLetters.LeaFolderDownText(found.LeaFolder) : NotFoundText;

    /// <summary>The search for an ID that matched no student. Unauthorised: no lookup at all, only the usual message.</summary>
    public static async Task<(string Message, EarlierLetterResult Found)> NotFoundAsync(AtsAuthority authority, Func<CancellationToken, Task<EarlierLetterResult>> find, CancellationToken ct = default)
    {
        if (!authority.Authorised) return (NotFoundText, EarlierLetterResult.Empty);
        EarlierLetterResult found;
        try { found = await find(ct).ConfigureAwait(false); }
        catch (Exception ex) when (ex is not OperationCanceledException) { LeaLog.Write("Earlier letter search failed: " + ex.GetType().Name); found = EarlierLetterResult.Empty; }
        return (Message(found), found);
    }
}

/// <summary>3.0.0 AQ (Frank, 21 Nov 2026 7:27pm): letter-only mode, for a former student with no unit data. Exemplar profiling loads as
/// normal when their account still exists. With no Exemplar data every unit shows ticked at 100% with a note to check by hand.</summary>
public static class LetterOnlyMode
{
    public const string VerifyText = "Please verify profiling/units before signing off.";
    public const string ModeText = "Letter only: this student has no unit data.";

    public static ProfilingSnapshot AllFull(IEnumerable<string> unitCodes) => new()
    {
        Loaded = true,
        AveragePercent = 100,
        Units = unitCodes.Distinct(StringComparer.OrdinalIgnoreCase).ToDictionary(c => c, _ => new UnitProfilingScores(100, 100), StringComparer.OrdinalIgnoreCase),
    };

    public static IReadOnlyDictionary<string, bool> AllTicked(IEnumerable<string> unitCodes) =>
        unitCodes.Distinct(StringComparer.OrdinalIgnoreCase).ToDictionary(c => c, _ => true, StringComparer.OrdinalIgnoreCase);

    /// <summary>No unit data: no profile, or a profile with no unit ticks at all.</summary>
    public static bool Applies(bool authorised, StudentProfile? profile) => authorised && (profile is null || profile.UnitFlags.Count == 0 || !profile.UnitFlags.Values.Any(v => v));

    /// <summary>The student's name from the ATS record, else the letter's file name.</summary>
    public static (string Given, string Family) Name(EarlierLetterResult found)
    {
        if (found.Record is { } r && (r.GivenName.Length > 0 || r.FamilyName.Length > 0)) return (r.GivenName, r.FamilyName);
        return found.Newest is { } n ? EarlierLetters.NameFromFile(n.FileName) : ("", "");
    }
}
