using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace VUSR.SharePoint.Core;

/// <summary>
/// A Certificate III student who leaves the Agreements Monitoring sheet is kept for 12 months when every unit of
/// that qualification is already complete, or the only units still open are its Authority to Sit gating units
/// (SWP/LET trigger, LEP trigger and licensed gate). UEE30820 uses UEEEL0012, UEEEL0039 and UEEEL0014. A later
/// Certificate III package uses the units and gating units saved for it. Certificate II and any other level are
/// deleted as before. The date they first left the sheet is stored on the agreement row. It is cleared if they
/// come back, and the row is deleted on a later import once 12 months have passed and they are still missing.
/// </summary>
public static partial class AgreementsRetention
{
    /// <summary>Agreement-row field. Not a column of the Agreements workbook. Missing on older rows, which means they have not dropped off.</summary>
    public const string FieldName = "Agreements Drop-off Date";

    public const int KeepMonths = 12;

    public readonly record struct Decision(bool Keep, DateTime? Stamp);

    /// <summary>The Certificate III qualification for this agreement row, or null when the course is not Certificate III.</summary>
    public static QualificationDefinition? CertIIIQualification(
        IReadOnlyDictionary<string, object?> row,
        IEnumerable<QualificationDefinition>? qualifications)
    {
        var all = Qualifications.WithUee30820(qualifications);
        var course = Qualifications.NormalizeCode(Text(row, "Course"));
        var courseTitle = Text(row, "Course Title");
        var code = course.Length > 0 ? course : BlockQualificationCode(Text(row, "Block Group Code"));
        if (code.Length == 0) return null;

        // An exact code wins. Otherwise the longest saved code the course starts with (UEE30820-01 follows UEE30820).
        // A course that is not in the list is not treated as UEE30820.
        var match = all.FirstOrDefault(q => Qualifications.NormalizeCode(q.Code) == code)
            ?? all.Where(q =>
                {
                    var saved = Qualifications.NormalizeCode(q.Code);
                    return saved.Length > 0 && code.StartsWith(saved, StringComparison.Ordinal);
                })
                .OrderByDescending(q => q.Code.Length)
                .FirstOrDefault();
        if (match is null || !IsCertificateIII(match, courseTitle)) return null;
        return match;
    }

    /// <summary>
    /// UEE30820 is Certificate III. A qualification saved under Settings, Qualifications is Certificate III unless its title,
    /// or the agreement course title, names another level (Certificate I, II or IV, or a diploma). A title that says Certificate III matches on its own.
    /// </summary>
    public static bool IsCertificateIII(QualificationDefinition qualification, string? courseTitle)
    {
        if (qualification.IsUee30820) return true;
        if (TitleIsCertificateIII(qualification.Title)) return true;
        if (TitleIsOtherLevel(qualification.Title) || TitleIsOtherLevel(courseTitle)) return false;
        if (TitleIsCertificateIII(courseTitle)) return true;
        // Settings, Qualifications holds the Certificate III packages. A saved code whose title does not name another level is one of them.
        return qualification.Code.Length > 0;
    }

    /// <summary>Gating units that may still be open: SWP/LET trigger, LEP trigger and licensed gate, for this qualification.</summary>
    public static IReadOnlySet<string> MayRemain(QualificationDefinition qualification)
    {
        var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        void Add(string? code)
        {
            var normalized = Qualifications.NormalizeCode(code);
            if (normalized.Length > 0) set.Add(normalized);
        }
        Add(qualification.SwpLetTriggerUnit);
        Add(qualification.LepTriggerUnit);
        Add(qualification.LicensedGateUnit);
        return set;
    }

    /// <summary>Every unit of <paramref name="qualification"/> is complete, except any combination of <see cref="MayRemain"/>.</summary>
    public static bool IsNearComplete(QualificationDefinition qualification, IReadOnlyDictionary<string, bool>? flags)
    {
        if (flags is null || qualification.UnitCodes.Count == 0) return false;
        var optional = MayRemain(qualification);
        foreach (var code in qualification.UnitCodes)
        {
            if (optional.Contains(code)) continue;
            if (!flags.TryGetValue(code, out var on) || !on) return false;
        }
        return true;
    }

    /// <summary>True once 12 calendar months have passed since <paramref name="droppedOn"/> (the anniversary day counts).</summary>
    public static bool Expired(DateTime droppedOn, DateTime today) =>
        today.Date >= droppedOn.Date.AddMonths(KeepMonths);

    /// <summary>
    /// A missing student is kept when <paramref name="qualification"/> is a near-complete Certificate III and the drop-off
    /// date is still inside 12 months. The first time they are missing, <see cref="Decision.Stamp"/> is today's date.
    /// </summary>
    public static Decision Decide(
        IReadOnlyDictionary<string, object?> row,
        IReadOnlyDictionary<string, bool>? flags,
        DateTime today,
        QualificationDefinition? qualification)
    {
        if (qualification is null || !IsNearComplete(qualification, flags)) return new Decision(false, null);
        var dropped = ReadDropOff(row);
        if (dropped is null) return new Decision(true, today.Date);
        if (Expired(dropped.Value, today)) return new Decision(false, null);
        return new Decision(true, null);
    }

    public static DateTime? ReadDropOff(IReadOnlyDictionary<string, object?> row)
    {
        if (!row.TryGetValue(FieldName, out var value) || value is null) return null;
        if (value is JsonElement element)
        {
            if (element.ValueKind is JsonValueKind.Null or JsonValueKind.Undefined) return null;
            value = element.ValueKind == JsonValueKind.String ? element.GetString() : element.ToString();
        }
        var parsed = AustralianDate.ParseOrNull(value);
        return parsed?.Date;
    }

    public static Dictionary<string, object?> Fields(DateTime? date) =>
        new(StringComparer.OrdinalIgnoreCase)
        {
            [FieldName] = date is null ? null : DateTime.SpecifyKind(date.Value.Date, DateTimeKind.Unspecified)
        };

    /// <summary>The qualification code at the front of a block group (UEE30820_252A, 22682VIC_26A).</summary>
    public static string BlockQualificationCode(string? blockGroup)
    {
        var block = (blockGroup ?? "").Trim();
        if (block.Length == 0) return "";
        var cut = block.IndexOf('_');
        return Qualifications.NormalizeCode(cut > 0 ? block[..cut] : block);
    }

    public static bool TitleIsCertificateIII(string? text) =>
        text is not null && CertificateIIIPattern().IsMatch(text);

    /// <summary>Certificate I, II or IV, or a diploma. Certificate III is not one of these.</summary>
    public static bool TitleIsOtherLevel(string? text) =>
        text is not null && (CertificateIIPattern().IsMatch(text) || CertificateIPattern().IsMatch(text) || CertificateIVPattern().IsMatch(text) || DiplomaPattern().IsMatch(text));

    static string Text(IReadOnlyDictionary<string, object?> row, string key)
    {
        if (!row.TryGetValue(key, out var value) || value is null) return "";
        return Convert.ToString(value, CultureInfo.InvariantCulture)?.Trim() ?? "";
    }

    [GeneratedRegex(@"\bCert(ificate)?\s*(III|3)\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex CertificateIIIPattern();

    [GeneratedRegex(@"\bCert(ificate)?\s*(II|2)\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex CertificateIIPattern();

    [GeneratedRegex(@"\bCert(ificate)?\s*I\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex CertificateIPattern();

    [GeneratedRegex(@"\bCert(ificate)?\s*(IV|4)\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex CertificateIVPattern();

    [GeneratedRegex(@"\b(Advanced\s+)?Diploma\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex DiplomaPattern();
}
