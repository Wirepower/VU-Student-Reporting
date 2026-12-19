using System.Text.Json;

namespace VUSR.SharePoint.Core;

/// <summary>One unit in a qualification (code and title as shown on Student Units).</summary>
public sealed record QualificationUnit(string Code, string Title);

/// <summary>
/// Per-qualification rules (test18). UEE30820 is seeded from the test17 hard-coded rules and behaves exactly as before.
/// A qualification without gating rules never shows the Authority to Sit buttons.
/// </summary>
public sealed class QualificationDefinition
{
    public string Code { get; init; } = "";
    public string Title { get; init; } = "";
    /// <summary>Units in Student Units display order.</summary>
    public IReadOnlyList<QualificationUnit> Units { get; init; } = Array.Empty<QualificationUnit>();
    /// <summary>Required completion order. Empty means "use the Units order".</summary>
    public IReadOnlyList<string> CompletionOrder { get; init; } = Array.Empty<string>();
    /// <summary>Unit that, when ticked, applies the SWP/LET average threshold (UEEEL0012 for UEE30820).</summary>
    public string SwpLetTriggerUnit { get; init; } = "";
    /// <summary>Unit that, when ticked, applies the LEP average threshold (UEEEL0039 for UEE30820).</summary>
    public string LepTriggerUnit { get; init; } = "";
    /// <summary>Unit that, with the LEP trigger, shows the Licensed (LEP) checkbox (UEEEL0014 for UEE30820).</summary>
    public string LicensedGateUnit { get; init; } = "";
    /// <summary>All of these must be ticked before the address / Authority panel appears.</summary>
    public IReadOnlyList<string> AddressPanelUnits { get; init; } = Array.Empty<string>();
    /// <summary>
    /// Units checked against the reduced (DV) minimum and left out of the average. Null means
    /// "use the DV units on the LEA/Profiling Thresholds tab" (UEE30820 default, same as test17).
    /// </summary>
    public IReadOnlyList<string>? ReducedThresholdUnits { get; init; }
    /// <summary>Optional Exemplar qualification ID. Blank uses the ID on the Exemplar tab.</summary>
    public string ExemplarQualificationId { get; init; } = "";

    public IReadOnlyList<string> UnitCodes => Units.Select(u => u.Code).ToArray();

    public IReadOnlyList<string> EffectiveCompletionOrder =>
        CompletionOrder.Count > 0 ? CompletionOrder : UnitCodes;

    public bool UsesThresholdsTabDvUnits => ReducedThresholdUnits is null;

    /// <summary>True when the SWP/LET trigger and the address-panel unit set are filled in.</summary>
    public bool HasGatingRules =>
        !string.IsNullOrWhiteSpace(SwpLetTriggerUnit) && AddressPanelUnits.Count > 0;

    public bool HasLicensedRule =>
        !string.IsNullOrWhiteSpace(LicensedGateUnit) && !string.IsNullOrWhiteSpace(LepTriggerUnit);

    public string CompletedText => Code + " - Completed";

    public string DisplayName => string.IsNullOrWhiteSpace(Title) ? Code : Code + " - " + Title;

    public bool IsUee30820 => string.Equals(Code, Qualifications.Uee30820Code, StringComparison.OrdinalIgnoreCase);

    public string TitleFor(string code) =>
        Units.FirstOrDefault(u => string.Equals(u.Code, code, StringComparison.OrdinalIgnoreCase))?.Title ?? "";

    /// <summary>Thresholds with the reduced-threshold unit list swapped for this qualification's list.</summary>
    public LeaThresholds ApplyTo(LeaThresholds? thresholds)
    {
        thresholds ??= LeaThresholds.V32Defaults;
        if (ReducedThresholdUnits is null) return thresholds;
        return new LeaThresholds
        {
            SwpLetAverageThreshold = thresholds.SwpLetAverageThreshold,
            LepAverageThreshold = thresholds.LepAverageThreshold,
            DvMinimumPercent = thresholds.DvMinimumPercent,
            DvUnitCodes = ReducedThresholdUnits
        };
    }

    public QualificationDefinition With(
        string? code = null, string? title = null, IReadOnlyList<QualificationUnit>? units = null,
        IReadOnlyList<string>? completionOrder = null, string? swpLet = null, string? lep = null,
        string? licensed = null, IReadOnlyList<string>? addressPanel = null,
        IReadOnlyList<string>? reduced = null, bool clearReduced = false, string? exemplarId = null) => new()
    {
        Code = code ?? Code,
        Title = title ?? Title,
        Units = units ?? Units,
        CompletionOrder = completionOrder ?? CompletionOrder,
        SwpLetTriggerUnit = swpLet ?? SwpLetTriggerUnit,
        LepTriggerUnit = lep ?? LepTriggerUnit,
        LicensedGateUnit = licensed ?? LicensedGateUnit,
        AddressPanelUnits = addressPanel ?? AddressPanelUnits,
        ReducedThresholdUnits = clearReduced ? null : reduced ?? ReducedThresholdUnits,
        ExemplarQualificationId = exemplarId ?? ExemplarQualificationId
    };
}

/// <summary>Which qualification was used for a student, and whether it fell back to UEE30820.</summary>
public sealed record QualificationResolution(QualificationDefinition Qualification, bool FellBack, string LogMessage);

public static class Qualifications
{
    public const string Uee30820Code = "UEE30820";
    public const string Uee30820Title = "Certificate III in Electrotechnology Electrician";
    /// <summary>The wording the built-in email templates use for UEE30820.</summary>
    public const string Uee30820TemplateText = "UEE30820 - Certificate III in Electrotechnology Electrician";

    public const string NoGatingMessage =
        "Authority to Sit is not set up for this qualification yet. In Settings, Qualifications, choose the SWP/LET trigger unit " +
        "and the units that must be ticked before the Authority section appears.";

    /// <summary>The test17 UEE30820 rules, built from the same lists test17 used.</summary>
    private static readonly Lazy<QualificationDefinition> Uee30820Lazy = new(BuildUee30820);
    public static QualificationDefinition Uee30820 => Uee30820Lazy.Value;

    private static QualificationDefinition BuildUee30820()
    {
        var titles = BuiltInDefaults.Units.ToDictionary(u => u.Code, u => u.Title, StringComparer.OrdinalIgnoreCase);
        return new QualificationDefinition
        {
            Code = Uee30820Code,
            Title = Uee30820Title,
            Units = SharePointSchema.UnitCodes
                .Select(c => new QualificationUnit(c, titles.TryGetValue(c, out var t) ? t : ""))
                .ToArray(),
            CompletionOrder = CompletionRules.CorrectOrder.ToArray(),
            SwpLetTriggerUnit = "UEEEL0012",
            LepTriggerUnit = "UEEEL0039",
            LicensedGateUnit = "UEEEL0014",
            AddressPanelUnits = LeaGating.AddressPanelUnits.ToArray(),
            ReducedThresholdUnits = null
        };
    }

    public static string NormalizeCode(string? code) =>
        (code ?? "").Replace("\u00A0", " ").Trim().ToUpperInvariant();

    /// <summary>
    /// Picks the qualification for a student's course code: an exact match first, then the longest code the course starts
    /// with (for example "UEE30820-01"). Falls back to UEE30820 when the code is blank or not set up.
    /// The log message never contains student details.
    /// </summary>
    public static QualificationResolution Resolve(string? courseCode, IEnumerable<QualificationDefinition>? all)
    {
        var list = WithUee30820(all);
        var fallback = list.First(q => q.IsUee30820);
        var course = NormalizeCode(courseCode);
        if (course.Length == 0)
            return new QualificationResolution(fallback, true,
                "Student qualification is unknown (no course code); using UEE30820 rules.");

        var exact = list.FirstOrDefault(q => NormalizeCode(q.Code) == course);
        if (exact is not null) return new QualificationResolution(exact, false, "");

        var prefix = list
            .Where(q => q.Code.Length > 0 && course.StartsWith(NormalizeCode(q.Code), StringComparison.Ordinal))
            .OrderByDescending(q => q.Code.Length)
            .FirstOrDefault();
        if (prefix is not null) return new QualificationResolution(prefix, false, "");

        var safeCode = new string(course.Where(char.IsLetterOrDigit).Take(16).ToArray());
        return new QualificationResolution(fallback, true,
            "Qualification " + safeCode + " is not set up in Settings, Qualifications; using UEE30820 rules.");
    }

    /// <summary>The list with UEE30820 always present (built-in rules when not saved).</summary>
    public static IReadOnlyList<QualificationDefinition> WithUee30820(IEnumerable<QualificationDefinition>? all)
    {
        var list = (all ?? Array.Empty<QualificationDefinition>())
            .Where(q => !string.IsNullOrWhiteSpace(q.Code))
            .GroupBy(q => NormalizeCode(q.Code))
            .Select(g => g.Last())
            .ToList();
        if (!list.Any(q => q.IsUee30820))
            list.Insert(0, Uee30820);
        return list;
    }

    /// <summary>A new qualification: the units given, completion order = unit order, no gating rules.</summary>
    public static QualificationDefinition NewQualification(string code, string title, IEnumerable<QualificationUnit>? units = null) => new()
    {
        Code = NormalizeCode(code),
        Title = (title ?? "").Trim(),
        Units = (units ?? Array.Empty<QualificationUnit>()).ToArray(),
        ReducedThresholdUnits = Array.Empty<string>()
    };

    /// <summary>True when this qualification has exactly the test17 UEE30820 unit set, so the V3.2 fixed layout can be used.</summary>
    public static bool UsesLegacyUee30820Layout(QualificationDefinition q)
    {
        var codes = q.UnitCodes;
        if (codes.Count != SharePointSchema.UnitCodes.Length) return false;
        var set = new HashSet<string>(codes, StringComparer.OrdinalIgnoreCase);
        return SharePointSchema.UnitCodes.All(set.Contains);
    }

    /// <summary>Codes that are not one of the 29 fixed StudentLogs columns (their ticks live in SAR_StudentUnitFlags).</summary>
    public static IReadOnlyList<string> ExtraUnitCodes(IEnumerable<QualificationDefinition> all)
    {
        var fixedSet = new HashSet<string>(SharePointSchema.UnitCodes, StringComparer.OrdinalIgnoreCase);
        return all.SelectMany(q => q.UnitCodes)
            .Select(NormalizeCode)
            .Where(c => c.Length > 0 && !fixedSet.Contains(c))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
    }

    public static bool IsFixedColumn(string code) =>
        SharePointSchema.UnitCodes.Contains(code, StringComparer.OrdinalIgnoreCase);

    /// <summary>Checks a definition before it is saved. Returns plain-English problems (empty when fine).</summary>
    public static IReadOnlyList<string> Validate(QualificationDefinition q)
    {
        var problems = new List<string>();
        if (string.IsNullOrWhiteSpace(q.Code)) problems.Add("Enter a qualification code.");
        if (q.Units.Count == 0) problems.Add("Add at least one unit.");
        var codes = new HashSet<string>(q.UnitCodes, StringComparer.OrdinalIgnoreCase);
        if (codes.Count != q.Units.Count) problems.Add("A unit code is listed more than once.");
        void Need(string label, string unit)
        {
            if (!string.IsNullOrWhiteSpace(unit) && !codes.Contains(unit))
                problems.Add(label + " " + unit + " is not one of this qualification's units.");
        }
        Need("SWP/LET trigger unit", q.SwpLetTriggerUnit);
        Need("LEP trigger unit", q.LepTriggerUnit);
        Need("Licensed checkbox unit", q.LicensedGateUnit);
        foreach (var u in q.AddressPanelUnits) Need("Address-panel unit", u);
        foreach (var u in q.ReducedThresholdUnits ?? Array.Empty<string>()) Need("Reduced-threshold unit", u);
        foreach (var u in q.CompletionOrder) Need("Completion-order unit", u);
        return problems;
    }

    // ---- storage shape (SAR_Qualifications row) ----

    public const string CodeField = "QualificationCode";
    public const string TitleField = "QualificationTitle";
    public const string UnitsField = "UnitsJson";
    public const string CompletionOrderField = "CompletionOrder";
    public const string SwpLetField = "SwpLetTriggerUnit";
    public const string LepField = "LepTriggerUnit";
    public const string LicensedField = "LicensedGateUnit";
    public const string AddressPanelField = "AddressPanelUnits";
    public const string ReducedField = "ReducedThresholdUnits";
    public const string UseThresholdsTabDvField = "UseThresholdsTabDvUnits";
    public const string ExemplarIdField = "ExemplarQualificationId";

    public static Dictionary<string, object?> ToFields(QualificationDefinition q) => new(StringComparer.OrdinalIgnoreCase)
    {
        ["Title"] = NormalizeCode(q.Code),
        [CodeField] = NormalizeCode(q.Code),
        [TitleField] = q.Title ?? "",
        [UnitsField] = JsonSerializer.Serialize(q.Units.Select(u => new UnitDto { Code = u.Code, Title = u.Title }).ToList()),
        [CompletionOrderField] = string.Join(", ", q.CompletionOrder),
        [SwpLetField] = q.SwpLetTriggerUnit ?? "",
        [LepField] = q.LepTriggerUnit ?? "",
        [LicensedField] = q.LicensedGateUnit ?? "",
        [AddressPanelField] = string.Join(", ", q.AddressPanelUnits),
        [ReducedField] = string.Join(", ", q.ReducedThresholdUnits ?? Array.Empty<string>()),
        [UseThresholdsTabDvField] = q.ReducedThresholdUnits is null,
        [ExemplarIdField] = q.ExemplarQualificationId ?? ""
    };

    public static QualificationDefinition? FromRow(IReadOnlyDictionary<string, object?> row)
    {
        var code = NormalizeCode(Text(row, CodeField));
        if (code.Length == 0) code = NormalizeCode(Text(row, "Title"));
        if (code.Length == 0) return null;
        var units = ParseUnits(Text(row, UnitsField));
        var useTab = row.TryGetValue(UseThresholdsTabDvField, out var flag) && StudentId.IsTruthyFlag(flag);
        return new QualificationDefinition
        {
            Code = code,
            Title = Text(row, TitleField),
            Units = units,
            CompletionOrder = LeaThresholds.ParseUnitCodes(Text(row, CompletionOrderField)),
            SwpLetTriggerUnit = NormalizeCode(Text(row, SwpLetField)),
            LepTriggerUnit = NormalizeCode(Text(row, LepField)),
            LicensedGateUnit = NormalizeCode(Text(row, LicensedField)),
            AddressPanelUnits = LeaThresholds.ParseUnitCodes(Text(row, AddressPanelField)),
            ReducedThresholdUnits = useTab ? null : LeaThresholds.ParseUnitCodes(Text(row, ReducedField)),
            ExemplarQualificationId = Text(row, ExemplarIdField)
        };
    }

    public static IReadOnlyList<QualificationUnit> ParseUnits(string? json)
    {
        if (string.IsNullOrWhiteSpace(json)) return Array.Empty<QualificationUnit>();
        try
        {
            var list = JsonSerializer.Deserialize<List<UnitDto>>(json) ?? new List<UnitDto>();
            return list
                .Select(d => new QualificationUnit(NormalizeCode(d.Code), (d.Title ?? "").Trim()))
                .Where(u => u.Code.Length > 0)
                .GroupBy(u => u.Code, StringComparer.OrdinalIgnoreCase)
                .Select(g => g.First())
                .ToArray();
        }
        catch (JsonException)
        {
            return Array.Empty<QualificationUnit>();
        }
    }

    /// <summary>Parses "CODE - Title" or "CODE, Title" lines (one unit per line) as typed or pasted in Settings.</summary>
    public static IReadOnlyList<QualificationUnit> ParseUnitLines(string? text)
    {
        var list = new List<QualificationUnit>();
        foreach (var raw in (text ?? "").Split('\n'))
        {
            var line = raw.Replace("\r", "").Replace("\t", " ").Trim();
            if (line.Length == 0) continue;
            string code, title;
            var dash = line.IndexOf(" - ", StringComparison.Ordinal);
            var comma = line.IndexOf(',');
            if (dash > 0) { code = line[..dash]; title = line[(dash + 3)..]; }
            else if (comma > 0) { code = line[..comma]; title = line[(comma + 1)..]; }
            else
            {
                var space = line.IndexOf(' ');
                code = space > 0 ? line[..space] : line;
                title = space > 0 ? line[(space + 1)..] : "";
            }
            code = NormalizeCode(code);
            if (code.Length == 0 || list.Any(u => string.Equals(u.Code, code, StringComparison.OrdinalIgnoreCase))) continue;
            list.Add(new QualificationUnit(code, title.Trim().TrimStart('-').Trim()));
        }
        return list;
    }

    public static string FormatUnitLines(IEnumerable<QualificationUnit> units) =>
        string.Join(Environment.NewLine, units.Select(u => string.IsNullOrWhiteSpace(u.Title) ? u.Code : u.Code + " - " + u.Title));

    private sealed class UnitDto
    {
        public string? Code { get; set; }
        public string? Title { get; set; }
    }

    private static string Text(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) ? value?.ToString()?.Trim() ?? "" : "";
}
