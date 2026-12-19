namespace VUSR.SharePoint.Core;

/// <summary>1.1.0: the assessment asked for on the Authority to Sit Bookings form. LET/SWP is the Safe assessment tick, LEP the Licensed tick.</summary>
public enum AtsAssessment { None, SwpLet, Lep }

/// <summary>1.1.0: the pre-check of one Authority to Sit application. Passed only when the Student units window would show the
/// Generate and Email buttons for that assessment (address aside) and profiling was loaded.</summary>
public sealed record AtsPrecheckResult(
    bool Passed,
    LeaUiState State,
    IReadOnlyList<string> Reasons,
    IReadOnlyList<string> MissingUnits,
    IReadOnlySet<string> Overridden,
    bool ProfilingLoaded);

/// <summary>1.1.0 (Frank Offer, 14 Nov 2026, 11:49pm): Authority to Sit applications pre-check. It is the Student units window's own
/// Authority to Sit logic: LeaGating.Evaluate with the unit ticks from the Unit Report (plus any unit tick overrides), the Exemplar
/// profiling snapshot and thresholds, the below 85 and below 100 rules and the qualification's gating. Nothing is copied.</summary>
public static class AuthorityToSitPrecheck
{
    public const string ProfilingNotLoaded = "Profiling not checked: ";
    public const string NoAddress = "No address on file. Add it in the Student units window before the PDF.";
    public const string NoAssessment = "The assessment type answer is not LET/SWP or LEP.";

    /// <summary>LET/SWP or LEP from the Bookings answer. LEP wins when both appear.</summary>
    public static AtsAssessment ParseAssessment(string? answer)
    {
        var a = (answer ?? "").ToUpperInvariant();
        bool Has(string w) => System.Text.RegularExpressions.Regex.IsMatch(a, @"(^|[^A-Z])" + w + "([^A-Z]|$)");
        if (Has("LEP")) return AtsAssessment.Lep;
        if (Has("LET") || Has("SWP")) return AtsAssessment.SwpLet;
        return AtsAssessment.None;
    }

    public static string Label(AtsAssessment a) => a switch { AtsAssessment.SwpLet => "LET/SWP", AtsAssessment.Lep => "LEP", _ => "" };

    /// <summary>The unit codes the Student units window shows for the qualification (its tick boxes).
    /// Touches SharePointSchema first, because building Qualifications.Uee30820 before SharePointSchema is initialised loops.</summary>
    public static IReadOnlyList<string> UnitCodes(QualificationDefinition? qualification)
    {
        if (qualification is null) _ = SharePointSchema.UnitCodes;
        return StudentUnitsLayoutPlanner.Build(qualification ?? Qualifications.Uee30820).Slots.Select(s => s.Code).ToList();
    }

    /// <summary>The flags the Student units window works with: its tick box codes only, read from the student's unit flags.</summary>
    public static Dictionary<string, bool> WindowFlags(IReadOnlyDictionary<string, bool>? unitFlags, QualificationDefinition? qualification)
    {
        var flags = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        foreach (var code in UnitCodes(qualification))
            flags[code] = unitFlags is not null && unitFlags.TryGetValue(code, out var on) && on;
        return flags;
    }

    public static AtsPrecheckResult Evaluate(
        IReadOnlyDictionary<string, bool> windowFlags,
        IEnumerable<UnitTickOverride>? overrides,
        string? address,
        AtsAssessment assessment,
        ProfilingSnapshot? profiling,
        string? profilingDetail,
        LeaThresholds? thresholds,
        QualificationDefinition? qualification)
    {
        var q = qualification ?? Qualifications.Uee30820;
        var merged = UnitTickOverrides.Apply(windowFlags, overrides?.Where(o => windowFlags.ContainsKey(o.UnitCode)), out var applied);
        var safe = assessment == AtsAssessment.SwpLet;
        var licensed = assessment == AtsAssessment.Lep;
        var state = LeaGating.Evaluate(merged, address, safe, licensed, profiling, thresholds, q);
        var reasons = new List<string>();
        var missing = new List<string>();
        if (assessment == AtsAssessment.None) reasons.Add(NoAssessment);
        if (state.GatingNotSetUp)
        {
            reasons.Add(Qualifications.NoGatingMessage);
            return new(false, state, reasons, missing, applied, profiling is { Loaded: true });
        }
        bool On(string code) => merged.TryGetValue(code, out var v) && v;
        missing.AddRange(q.AddressPanelUnits.Where(c => !On(c)));
        if (missing.Count > 0) reasons.Add("Not ticked in the Unit Report: " + string.Join(", ", missing) + ".");
        if (licensed)
        {
            var lep = new[] { q.LicensedGateUnit, q.LepTriggerUnit }.Where(c => !string.IsNullOrWhiteSpace(c) && !On(c)).ToList();
            if (!q.HasLicensedRule) reasons.Add(NoLepRule);
            else if (lep.Count > 0) { reasons.Add("LEP needs " + string.Join(" and ", lep) + " ticked."); missing.AddRange(lep.Where(c => !missing.Contains(c))); }
        }
        var t = q.ApplyTo(thresholds ?? LeaThresholds.V32Defaults);
        if (state.ShowBelow100Label) reasons.Add(t.BelowLepText);
        else if (state.ShowBelow85Label) reasons.Add(t.BelowSwpLetText);
        if (state.BlockedByProfiling && profiling is not null && LeaGating.HasReducedThresholdUnitBelowMinimum(profiling, t))
            reasons.Add(string.Join(" and ", t.DvUnitCodes) + " need at least " + t.DvMinimumPercent.ToString("0", System.Globalization.CultureInfo.InvariantCulture) + "% in Experience and Demonstration.");
        var loaded = profiling is { Loaded: true };
        if (!loaded) reasons.Add(ProfilingNotLoaded + (string.IsNullOrWhiteSpace(profilingDetail) ? LeaGating.ApiUnavailableText : profilingDetail));
        if (string.IsNullOrWhiteSpace(address)) reasons.Add(NoAddress);
        var assessmentShown = safe ? state.ShowAddressPanel : licensed && state.ShowLicensedCheckbox;
        var passed = assessment != AtsAssessment.None && assessmentShown && !state.BlockedByProfiling && loaded && !string.IsNullOrWhiteSpace(address) && reasons.Count == 0;
        return new(passed, state, reasons, missing, applied, loaded);
    }

    public const string ReadyLabel = "Ready";
    public const string CheckingLabel = "Checking…";

    /// <summary>Grid cell text: Ready when the pre-check passed, Checking… when it has not run, otherwise missing unit codes first
    /// and then short reasons (profiling below 85/100, DV units, profiling not loaded, no address, assessment type).</summary>
    public static string Compact(AtsPrecheckResult? result)
    {
        if (result is null) return CheckingLabel;
        if (result.Passed) return ReadyLabel;
        var parts = new List<string>();
        if (result.MissingUnits.Count > 0) parts.Add(string.Join(", ", result.MissingUnits));
        if (result.State.ShowBelow100Label) parts.Add("profiling below 100");
        else if (result.State.ShowBelow85Label) parts.Add("profiling below 85");
        if (result.Reasons.Any(r => r.Contains("Experience and Demonstration", StringComparison.Ordinal))) parts.Add("DV units");
        if (!result.ProfilingLoaded || result.Reasons.Any(r => r.StartsWith(ProfilingNotLoaded, StringComparison.Ordinal))) parts.Add("profiling not loaded");
        if (result.Reasons.Contains(NoAddress)) parts.Add("no address");
        if (result.Reasons.Contains(NoAssessment)) parts.Add("assessment type");
        foreach (var r in result.Reasons)
        {
            if (r.StartsWith("Not ticked in the Unit Report:", StringComparison.Ordinal)) continue;
            if (r.StartsWith("LEP needs ", StringComparison.Ordinal)) continue;
            if (r.Contains("Experience and Demonstration", StringComparison.Ordinal)) continue;
            if (r.StartsWith(ProfilingNotLoaded, StringComparison.Ordinal) || r == NoAddress || r == NoAssessment) continue;
            if (result.State.ShowBelow100Label || result.State.ShowBelow85Label)
            {
                // Already represented as profiling below 85/100 when those flags are on.
                if (r.Contains("Profiling below", StringComparison.OrdinalIgnoreCase) || r.Contains("doesn't meet requirements", StringComparison.Ordinal)) continue;
            }
            if (!parts.Contains(r, StringComparer.OrdinalIgnoreCase)) parts.Add(r.TrimEnd('.'));
        }
        return parts.Count == 0 ? "Not ready" : string.Join("; ", parts);
    }

    /// <summary>Tooltip: the full pre-check Reasons, or Ready / Checking….</summary>
    public static string Tip(AtsPrecheckResult? result)
    {
        if (result is null) return CheckingLabel;
        if (result.Passed) return ReadyLabel;
        return result.Reasons.Count == 0 ? "Not ready" : string.Join("\n", result.Reasons);
    }

    /// <summary>The outstanding list for the Email outstanding template ({Outstanding}): missing units by code and name, then
    /// profiling below threshold, DV minimums and a missing address, taken from the same AtsPrecheckResult (no new rules).</summary>
    public static IReadOnlyList<string> OutstandingLines(AtsPrecheckResult result, QualificationDefinition? qualification)
    {
        var q = qualification ?? Qualifications.Uee30820;
        var lines = new List<string>();
        foreach (var code in result.MissingUnits)
        {
            var title = q.TitleFor(code);
            lines.Add(string.IsNullOrWhiteSpace(title) ? code : code + " " + title);
        }
        foreach (var r in result.Reasons)
        {
            if (r.StartsWith("Not ticked in the Unit Report:", StringComparison.Ordinal)) continue;
            if (r.StartsWith("LEP needs ", StringComparison.Ordinal)) continue;
            if (StaffOnly(r)) continue;
            lines.Add(r.TrimEnd('.'));
        }
        return lines;
    }

    /// <summary>3.0.0 L (Frank, 19 Nov 2026 8:40am): staff checks shown on screen only, never in the student's [outstanding] list.</summary>
    public static bool StaffOnly(string reason) =>
        reason == NoAddress || reason == NoAssessment || reason == Qualifications.NoGatingMessage || reason == NoLepRule
        || reason.StartsWith(ProfilingNotLoaded, StringComparison.Ordinal);

    public const string NoLepRule = "This qualification has no LEP rule.";
    public const string NothingForStudent = "Not sent. Nothing on the student's list is outstanding. The pre-check only failed on staff checks: ";

    /// <summary>Null when there is something to tell the student, else why the email is not sent (for staff).</summary>
    public static string? NothingToSend(AtsPrecheckResult result, QualificationDefinition? qualification) =>
        OutstandingLines(result, qualification).Count > 0 ? null
        : NothingForStudent + string.Join(" ", result.Reasons.Where(StaffOnly).DefaultIfEmpty("no reason recorded."));

    public static string OutstandingText(AtsPrecheckResult result, QualificationDefinition? qualification, bool html)
    {
        var lines = OutstandingLines(result, qualification);
        if (lines.Count == 0) return "";
        if (!html) return string.Join(Environment.NewLine, lines.Select(l => "• " + l));
        return string.Join("<br>", lines.Select(l => "• " + System.Net.WebUtility.HtmlEncode(l)));
    }

        /// <summary>The Student units window's profiling load (Refresh Profiling): the Exemplar client for the qualification, the saved
    /// Exemplar email override or the personal email, and the window's unit codes. Read only.</summary>
    public static async Task<(ProfilingSnapshot? Snapshot, string Detail, bool Configured)> LoadProfilingAsync(
        ISiteStore store, AppSettings settings, QualificationDefinition? qualification, StudentProfile? profile, string studentId, IEnumerable<string>? unitCodes = null)
    {
        var q = qualification ?? Qualifications.Uee30820;
        var client = ExemplarSession.Get(AppSettingsCopy.ForQualification(settings, q.ExemplarQualificationId));
        if (!client.IsConfigured) return (null, LeaGating.ApiUnavailableText, false);
        var email = await ExemplarOverrides.GetAsync(store, studentId) ?? profile?.PersonalEmail;
        var result = await client.GetUnitProgressAsync(profile?.GivenName ?? "", profile?.FamilyName ?? "", email, unitCodes ?? UnitCodes(q), studentId: studentId);
        return result.IsSuccessful
            ? (result.ToSnapshot(), "Profiling percentages loaded.", true)
            : (null, string.IsNullOrWhiteSpace(result.DetailText) ? LeaGating.ApiUnavailableText : result.DetailText, true);
    }
}
