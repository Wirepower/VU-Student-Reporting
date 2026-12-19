using System.Globalization;
using System.Net;
using System.Text;

namespace VUSR.SharePoint.Core;

public sealed class ProfilingSnapshot
{
    public bool Loaded { get; init; }
    public double? AveragePercent { get; init; }
    public IReadOnlyDictionary<string, UnitProfilingScores> Units { get; init; } =
        new Dictionary<string, UnitProfilingScores>(StringComparer.OrdinalIgnoreCase);
}

public sealed record UnitProfilingScores(double? Experience, double? Demonstration);

public sealed class LeaUiState
{
    public bool ShowAddressPanel { get; init; }
    public bool ShowLicensedCheckbox { get; init; }
    public bool ShowGenerateButtons { get; init; }
    public bool ShowProfilingCorrespondence { get; init; }
    public bool ShowBelow85Label { get; init; }
    public bool ShowBelow100Label { get; init; }
    public bool BlockedByProfiling { get; init; }
    /// <summary>test18: the student's qualification has no Authority to Sit gating rules, so no Authority buttons show.</summary>
    public bool GatingNotSetUp { get; init; }
    /// <summary>3.0.0 AQ: the same rules before the profiling block (authorised users see every control so profiling can be checked by hand).</summary>
    public bool AddressUnitsDone { get; init; }
    public bool LicensedEligible { get; init; }
    public bool GenerateReady { get; init; }
}

/// <summary>Port of v3.2 StudentUnits LEA button visibility and profiling gates.</summary>
public static class LeaGating
{
    public const string ApiUnavailableText = "Profiling API currently unavailable. Using current checkbox/SQL state only.";
    public const string Below85Text = "Profiling below 85%, Student doesn't meet requirements";
    public const string Below100Text = "Profiling below 100%, Student doesn't meet requirements";

    public const string SafeAssessmentLabel = "Authority to Attempt Safe Working Practice assessment";
    public const string WhichAssessmentLabel = "Which Assessment (Tick one or both if applicable?)";
    public const string LicensedAssessmentLabel = "Authorisation to Attempt Licenced Electrician's Assessment";
    public const string LeaEmailSubject = "Congratulations - LEA Authorisation Form";
    public const string ProfilingEmailSubject = "Profiling Outcome - Insufficient Cards";
    /// <summary>v3.2 hard-coded CC on the LEA / profiling correspondence draft (not EmailSettings.Admin). EHA-63 (5 Dec 2026): from the VU
    /// installer only (presets.json LeaAdminCc, the same address as before); blank in the generic build.</summary>
    public static string LegacyAdminCc => OrgPresets.Get(OrgPresets.LeaAdminCc);

    public const double ReducedThresholdPercent = 50.0;
    public const double Ueeel0012ThresholdPercent = 85.0;
    public const double Ueeel0039ThresholdPercent = 100.0;

    public static readonly string[] ReducedThresholdUnitCodes = { "UEEDV0005", "UEEDV0008" };

    /// <summary>
    /// v3.2 UpdateButtonVisibility "allChecked" list omits UEEEL0039. The address / Safe assessment
    /// panel appears when these 28 units are ticked.
    /// </summary>
    public static readonly string[] AddressPanelUnits =
    {
        "UEECO0023", "UEECD0007", "UEECD0019", "UEECD0020", "UEECD0051",
        "UEECD0046", "UEECD0044", "UEEEL0021", "UEEEL0019", "UEERE0001",
        "UEEEL0023", "UEEEL0020", "UEEEL0025", "UEEEL0024", "UEEEL0008",
        "UEEEL0009", "UEEEL0010", "UEEDV0005", "UEEDV0008", "UEEEL0003",
        "UEEEL0018", "UEEEL0005", "UEECD0016", "UEEEL0047", "HLTAID009",
        "UETDRRF004", "UEEEL0012", "UEEEL0014"
    };

    /// <summary>
    /// Units that can reveal the "Profiling below 85%..." label: UEEEL0014, UEEEL0012 and UEEEL0039
    /// on UEE30820, or the qualification's LicensedGateUnit, SwpLetTriggerUnit and LepTriggerUnit.
    /// </summary>
    public static bool Below85LabelUnitsTicked(IReadOnlyDictionary<string, bool> flags, QualificationDefinition? qualification = null)
    {
        bool On(string? code) => !string.IsNullOrWhiteSpace(code) && flags.TryGetValue(code, out var value) && value;
        var q = qualification ?? Qualifications.Uee30820;
        return On(q.LicensedGateUnit) || On(q.SwpLetTriggerUnit) || On(q.LepTriggerUnit);
    }

    public static LeaUiState Evaluate(
        IReadOnlyDictionary<string, bool> flags,
        string? address,
        bool safeChecked,
        bool licensedChecked,
        ProfilingSnapshot? profiling = null,
        LeaThresholds? thresholds = null) =>
        Evaluate(flags, address, safeChecked, licensedChecked, profiling, thresholds, null);

    /// <summary>
    /// test18: the same rules with the trigger units, address-panel set and reduced-threshold units taken from the
    /// qualification. A null qualification uses UEE30820 (identical to test17).
    /// </summary>
    public static LeaUiState Evaluate(
        IReadOnlyDictionary<string, bool> flags,
        string? address,
        bool safeChecked,
        bool licensedChecked,
        ProfilingSnapshot? profiling,
        LeaThresholds? thresholds,
        QualificationDefinition? qualification)
    {
        bool On(string code) => !string.IsNullOrWhiteSpace(code) && flags.TryGetValue(code, out var value) && value;
        var q = qualification ?? Qualifications.Uee30820;
        if (!q.HasGatingRules)
            return new LeaUiState { GatingNotSetUp = true };
        thresholds = q.ApplyTo(thresholds ?? LeaThresholds.V32Defaults);

        var allAddressUnits = q.AddressPanelUnits.All(On);
        var showLicensed = q.HasLicensedRule && On(q.LicensedGateUnit) && On(q.LepTriggerUnit);
        var showGenerate = allAddressUnits &&
                           !string.IsNullOrWhiteSpace(address) &&
                           (safeChecked || licensedChecked);

        var below85 = false;
        var below100 = false;
        var reducedFail = false;
        var averageBelowSwpLet = false;
        if (profiling is { Loaded: true })
        {
            var avg = ComputeAveragePercent(profiling.Units, thresholds) ?? profiling.AveragePercent;
            averageBelowSwpLet = avg.HasValue && avg.Value < thresholds.SwpLetAverageThreshold;
            // The 85% average itself is unchanged: the generate-button block still requires the SWP/LET trigger unit.
            below85 = On(q.SwpLetTriggerUnit) && averageBelowSwpLet;
            below100 = On(q.LepTriggerUnit) && avg.HasValue && avg.Value < thresholds.LepAverageThreshold;
            reducedFail = HasReducedThresholdUnitBelowMinimum(profiling, thresholds);
        }

        // Frank, 6 Dec 2026 10:58am: the "Profiling below 85%..." label (and the same wording in
        // generated / emailed precheck reasons) only shows when at least one of UEEEL0014, UEEEL0012
        // or UEEEL0039 is ticked (the qualification's licensed, SWP/LET and LEP trigger units) and
        // the existing below-85% average or reduced-unit rule is met. Ticking or unticking those
        // boxes refreshes the label through UpdateLeaUi. When the average is also below 100%, the
        // 85% wording is the one shown.
        var showBelow85 = (averageBelowSwpLet || reducedFail) && Below85LabelUnitsTicked(flags, q);
        var blocked = below85 || below100 || reducedFail;
        return new LeaUiState
        {
            ShowAddressPanel = allAddressUnits && !blocked,
            ShowLicensedCheckbox = showLicensed && !blocked,
            ShowGenerateButtons = showGenerate && !blocked,
            ShowProfilingCorrespondence = blocked,
            ShowBelow85Label = showBelow85,
            ShowBelow100Label = below100 && !showBelow85,
            BlockedByProfiling = blocked,
            AddressUnitsDone = allAddressUnits,
            LicensedEligible = showLicensed,
            GenerateReady = showGenerate
        };
    }

    public static bool HasReducedThresholdUnitBelowMinimum(ProfilingSnapshot profiling, LeaThresholds? thresholds = null)
    {
        thresholds ??= LeaThresholds.V32Defaults;
        foreach (var code in thresholds.DvUnitCodes)
        {
            profiling.Units.TryGetValue(code, out var scores);
            if (scores is null || !scores.Experience.HasValue || !scores.Demonstration.HasValue)
                return true;
            if (scores.Experience.Value < thresholds.DvMinimumPercent || scores.Demonstration.Value < thresholds.DvMinimumPercent)
                return true;
        }
        return false;
    }

    /// <summary>
    /// V3.2 UpdateAveragePercentageLabel: mean of EXP averages and DEMO averages over parseable
    /// percentages, skipping N/A and excluding the DV unit list (UEEDV0005/UEEDV0008 by default).
    /// </summary>
    public static double? ComputeAveragePercent(
        IReadOnlyDictionary<string, UnitProfilingScores>? units,
        LeaThresholds? thresholds = null)
    {
        if (units is null || units.Count == 0) return null;
        thresholds ??= LeaThresholds.V32Defaults;
        double expSum = 0, demoSum = 0;
        var expCount = 0;
        var demoCount = 0;
        foreach (var pair in units)
        {
            if (thresholds.IsDvUnit(pair.Key)) continue;
            if (pair.Value.Experience is double exp)
            {
                expSum += exp;
                expCount++;
            }
            if (pair.Value.Demonstration is double demo)
            {
                demoSum += demo;
                demoCount++;
            }
        }
        if (expCount == 0 && demoCount == 0) return null;
        double combined;
        if (expCount > 0 && demoCount > 0)
            combined = ((expSum / expCount) + (demoSum / demoCount)) / 2.0;
        else if (expCount > 0)
            combined = expSum / expCount;
        else
            combined = demoSum / demoCount;
        return Math.Round(combined, 0, MidpointRounding.ToEven);
    }

    public static IReadOnlyList<string> BelowThresholdUnitCodes(ProfilingSnapshot? profiling, LeaThresholds? thresholds = null) =>
        BelowThresholdUnitCodes(profiling, thresholds, null);

    /// <summary>test18: units checked in the qualification's completion order (UEE30820 when null).</summary>
    public static IReadOnlyList<string> BelowThresholdUnitCodes(ProfilingSnapshot? profiling, LeaThresholds? thresholds, QualificationDefinition? qualification)
    {
        if (profiling is not { Loaded: true }) return Array.Empty<string>();
        var q = qualification ?? Qualifications.Uee30820;
        thresholds = q.ApplyTo(thresholds ?? LeaThresholds.V32Defaults);
        var list = new List<string>();
        foreach (var code in q.EffectiveCompletionOrder)
        {
            profiling.Units.TryGetValue(code, out var scores);
            var threshold = thresholds.IsDvUnit(code) ? thresholds.DvMinimumPercent : 100.0;
            var exp = scores?.Experience;
            var demo = scores?.Demonstration;
            if (!exp.HasValue || !demo.HasValue || exp.Value < threshold || demo.Value < threshold)
                list.Add(code);
        }
        return list;
    }

    public static string BuildProfilingCorrespondenceHtml(
        string studentName,
        bool below100,
        IEnumerable<(string Code, string Title, string ExceptionReport, double? Experience, double? Demonstration)> underTarget)
    {
        var requirement = below100 ? "Requirement: 100%" : "Requirement: 100%";
        if (!below100) requirement = "Requirement: 85% (or 50% EXP/DEMO for UEEDV0005 and UEEDV0008)";
        // v3.2 always wrote "Requirement: 100%" in both branches; match that wording.
        requirement = "Requirement: 100%";

        var body =
            "Hi " + studentName + "," + Environment.NewLine + Environment.NewLine +
            "Your profiling cards currently do not meet the required thresholds for progression." + Environment.NewLine +
            requirement + Environment.NewLine + Environment.NewLine +
            "Please continue submitting profiling cards, use the below improvement requirements to assist in your card entries and monitor your exemplar profiling to ensure you meet the targets before re-applying.";

        var html = WebUtility.HtmlEncode(body).Replace("\r\n", "<br>").Replace("\n", "<br>");
        var listed = underTarget
            .Where(unit => !string.IsNullOrWhiteSpace(unit.ExceptionReport))
            .Select(unit => (new ProfilingUnitResult(unit.Code, unit.Title, unit.Experience, unit.Demonstration), unit.ExceptionReport));
        var list = ProfilingCorrespondence.BuildUnitListHtml(listed);
        if (list.Length > 0)
            html += "<br><br>" + list;
        html += "<br><br>Kind regards,<br>Electrotechnology Administration";
        return html;
    }

    public static string BuildLeaCongratulationsHtml(string studentName)
    {
        var body =
            "Hi " + studentName + "," + Environment.NewLine + Environment.NewLine +
            "Congratulations. Please find attached your completed LEA Authorisation Form." + Environment.NewLine + Environment.NewLine +
            "Kind regards," + Environment.NewLine +
            "Electrotechnology Administration";
        return WebUtility.HtmlEncode(body).Replace("\r\n", "<br>").Replace("\n", "<br>");
    }
}
