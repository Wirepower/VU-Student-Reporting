using System.Globalization;
using System.Net;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace VUSR.SharePoint.Core;

/// <summary>Editable Profiling Correspondence email (subject and HTML body).</summary>
public sealed class ProfilingEmailTemplate
{
    public string Subject { get; init; } = ProfilingCorrespondence.DefaultSubject;
    public string HtmlBody { get; init; } = ProfilingCorrespondence.DefaultBodyHtml;
}

/// <summary>Per-unit setting for the Profiling Correspondence unit list.</summary>
public sealed record ProfilingUnitSetting(string Code, bool Include, string Text);

/// <summary>One student unit that is under target.</summary>
public sealed record ProfilingUnitResult(string Code, string Title, double? Experience, double? Demonstration);

public static class ProfilingCorrespondence
{
    public const string UnitsToken = "[unitsRequiringImprovement]";
    public const string TemplateTitle = "Profiling Correspondence";
    public const string UnitsTitle = "Profiling Correspondence - Units";

    public const string DefaultSubject = "Profiling Outcome - Insufficient Cards";

    public const string DefaultBodyHtml =
        "Hi [studentName],<br><br>" +
        "Your profiling cards currently do not meet the required thresholds for progression.<br>" +
        "Requirement: 100%<br><br>" +
        "Please continue submitting profiling cards, use the below improvement requirements to assist in your card entries and monitor your exemplar profiling to ensure you meet the targets before re-applying." +
        "<br><br>" + UnitsToken +
        "<br><br>Kind regards,<br>Electrotechnology Administration";

    public static readonly IReadOnlyList<EmailPlaceholder> Placeholders = new[]
    {
        new EmailPlaceholder("[studentFirstname]", "Student's given name"),
        new EmailPlaceholder("[studentSurname]", "Student's family name"),
        new EmailPlaceholder("[studentName]", "Student's full name"),
        new EmailPlaceholder("[studentID]", "Student ID"),
        new EmailPlaceholder("[TeacherName]", "Reporting teacher's name"),
        new EmailPlaceholder("[Todaydate]", "Today's date"),
        new EmailPlaceholder(UnitsToken, "List of ticked units the student is under target on")
    };

    public static bool IsReservedTitle(string? title)
    {
        var t = (title ?? "").Trim();
        return t.Equals(TemplateTitle, StringComparison.OrdinalIgnoreCase) ||
               t.Equals(UnitsTitle, StringComparison.OrdinalIgnoreCase) ||
               t.StartsWith(UnitsTitle + " ", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Row title holding the unit ticks and text for a qualification. UEE30820 keeps the test17 title
    /// "Profiling Correspondence - Units"; others use "Profiling Correspondence - Units [CODE]".
    /// </summary>
    public static string UnitsTitleFor(string? qualificationCode)
    {
        var code = Qualifications.NormalizeCode(qualificationCode);
        return code.Length == 0 || code == Qualifications.Uee30820Code ? UnitsTitle : UnitsTitle + " [" + code + "]";
    }

    /// <summary>
    /// Defaults for a qualification: UEE30820 uses the test17 defaults (built-in text). Other qualifications start
    /// with every unit ticked and blank text.
    /// </summary>
    public static IReadOnlyList<ProfilingUnitSetting> DefaultUnitSettings(QualificationDefinition? qualification)
    {
        if (qualification is null || qualification.IsUee30820) return DefaultUnitSettings();
        return qualification.Units.Select(u => new ProfilingUnitSetting(u.Code, true, "")).ToList();
    }

    public static IReadOnlyList<ProfilingUnitSetting> MergeUnitSettings(IEnumerable<ProfilingUnitSetting>? saved, QualificationDefinition? qualification)
    {
        var map = (saved ?? Array.Empty<ProfilingUnitSetting>())
            .Where(s => !string.IsNullOrWhiteSpace(s.Code))
            .GroupBy(s => s.Code.Trim(), StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key, g => g.Last(), StringComparer.OrdinalIgnoreCase);
        var defaults = DefaultUnitSettings(qualification).ToList();
        // UEE30820 units added in Settings, Qualifications start ticked with blank text.
        if (qualification is not null && qualification.IsUee30820)
            foreach (var u in qualification.Units)
                if (!defaults.Any(d => string.Equals(d.Code, u.Code, StringComparison.OrdinalIgnoreCase)))
                    defaults.Add(new ProfilingUnitSetting(u.Code, true, ""));
        return defaults
            .Select(d => map.TryGetValue(d.Code, out var s) ? new ProfilingUnitSetting(d.Code, s.Include, s.Text ?? "") : d)
            .ToList();
    }

    public static IReadOnlyList<ProfilingUnitSetting> DeserializeUnits(string? json, QualificationDefinition? qualification)
    {
        if (qualification is null) return DeserializeUnits(json);
        if (string.IsNullOrWhiteSpace(json)) return MergeUnitSettings(null, qualification);
        try
        {
            var list = JsonSerializer.Deserialize<List<UnitDto>>(json) ?? new List<UnitDto>();
            return MergeUnitSettings(list.Select(d => new ProfilingUnitSetting(d.Code ?? "", d.Include, d.Text ?? "")), qualification);
        }
        catch (JsonException)
        {
            return MergeUnitSettings(null, qualification);
        }
    }

    /// <summary>test18: filter against the qualification's unit settings.</summary>
    public static IReadOnlyList<(ProfilingUnitResult Unit, string Text)> FilterUnits(
        IEnumerable<ProfilingUnitResult> underTarget,
        IEnumerable<ProfilingUnitSetting> settings,
        QualificationDefinition? qualification)
    {
        if (qualification is null) return FilterUnits(underTarget, settings);
        var map = MergeUnitSettings(settings, qualification).ToDictionary(s => s.Code, s => s, StringComparer.OrdinalIgnoreCase);
        var result = new List<(ProfilingUnitResult, string)>();
        foreach (var unit in underTarget)
        {
            if (!map.TryGetValue(unit.Code, out var s)) continue;
            if (!s.Include) continue;
            if (string.IsNullOrWhiteSpace(s.Text)) continue;
            result.Add((unit, s.Text));
        }
        return result;
    }

    public static ProfilingEmailTemplate DefaultTemplate() => new();

    /// <summary>Default settings for all units: ticked, with the built-in ExceptionReport text.</summary>
    public static IReadOnlyList<ProfilingUnitSetting> DefaultUnitSettings() =>
        BuiltInDefaults.Units.Select(u => new ProfilingUnitSetting(u.Code, true, u.ExceptionReport ?? "")).ToList();

    /// <summary>Merges saved settings over the defaults. Units missing from the saved list use defaults.</summary>
    public static IReadOnlyList<ProfilingUnitSetting> MergeUnitSettings(IEnumerable<ProfilingUnitSetting>? saved)
    {
        var map = (saved ?? Array.Empty<ProfilingUnitSetting>())
            .Where(s => !string.IsNullOrWhiteSpace(s.Code))
            .GroupBy(s => s.Code.Trim(), StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key, g => g.Last(), StringComparer.OrdinalIgnoreCase);
        return DefaultUnitSettings()
            .Select(d => map.TryGetValue(d.Code, out var s) ? new ProfilingUnitSetting(d.Code, s.Include, s.Text ?? "") : d)
            .ToList();
    }

    public static string SerializeUnits(IEnumerable<ProfilingUnitSetting> settings) =>
        JsonSerializer.Serialize(settings.Select(s => new UnitDto { Code = s.Code, Include = s.Include, Text = s.Text }).ToList());

    public static IReadOnlyList<ProfilingUnitSetting> DeserializeUnits(string? json)
    {
        if (string.IsNullOrWhiteSpace(json)) return MergeUnitSettings(null);
        try
        {
            var list = JsonSerializer.Deserialize<List<UnitDto>>(json) ?? new List<UnitDto>();
            return MergeUnitSettings(list.Select(d => new ProfilingUnitSetting(d.Code ?? "", d.Include, d.Text ?? "")));
        }
        catch (JsonException)
        {
            return MergeUnitSettings(null);
        }
    }

    private sealed class UnitDto
    {
        public string? Code { get; set; }
        public bool Include { get; set; } = true;
        public string? Text { get; set; }
    }

    /// <summary>
    /// Keeps only ticked units that are under target, in the order given. Units with blank
    /// improvement text are left out, as they were before test17.
    /// </summary>
    public static IReadOnlyList<(ProfilingUnitResult Unit, string Text)> FilterUnits(
        IEnumerable<ProfilingUnitResult> underTarget,
        IEnumerable<ProfilingUnitSetting> settings)
    {
        var map = MergeUnitSettings(settings).ToDictionary(s => s.Code, s => s, StringComparer.OrdinalIgnoreCase);
        var result = new List<(ProfilingUnitResult, string)>();
        foreach (var unit in underTarget)
        {
            if (!map.TryGetValue(unit.Code, out var s)) continue;
            if (!s.Include) continue;
            if (string.IsNullOrWhiteSpace(s.Text)) continue;
            result.Add((unit, s.Text));
        }
        return result;
    }

    /// <summary>
    /// Shared "Units requiring improvement" list used by Email Profiling Correspondence and the
    /// Exemplar Profiling Outstanding Alert. Same units, N/A handling, rounding and guidance for both.
    /// Empty when nothing is listed.
    /// </summary>
    public const string UnitListHeading = "Units requiring improvement:";
    public const string SubmitCardsLandmark = "kindly submit all outstanding profiling cards and have them verified at your earliest convenience.";
    public const string EsvLandmark = "For additional information, please refer to the guidelines provided by Energy Safe Victoria";
    public const string OutstandingAlertSubject = "Exemplar Profiling Outstanding Alert";

    /// <summary>
    /// Frank, 6 Dec 2026 11:18am: sits in the Email Profiling Correspondence units section only
    /// (not the Exemplar Profiling Outstanding Alert), immediately before the heading, and only when
    /// the units list is shown. [studentName] is the same placeholder as the rest of the email.
    /// </summary>
    public const string UnitsIntroText =
        "Based on [studentName]'s current stage in the course, the units below need further profiling. The aim is for every unit to reach 100% for both Experience and Demonstration for successful completion of the qualification. Please use this list as a guide to plan the work your apprentice still needs to complete.";

    public static string FormatUnitPercent(double? value) =>
        value.HasValue
            ? ExemplarUnitProgressParser.WholePercent(value.Value).ToString(CultureInfo.InvariantCulture) + "%"
            : "N/A";

    /// <summary>The unit list as HTML, or an empty string when there are no units.</summary>
    public static string BuildUnitListHtml(IEnumerable<(ProfilingUnitResult Unit, string Text)> units)
    {
        var items = new StringBuilder();
        foreach (var (unit, text) in units)
        {
            var exp = FormatUnitPercent(unit.Experience);
            var demo = FormatUnitPercent(unit.Demonstration);
            items.Append("<li><b>")
                .Append(WebUtility.HtmlEncode(unit.Code + ": " + unit.Title))
                .Append("</b><br>Experience: ")
                .Append(WebUtility.HtmlEncode(exp))
                .Append(" | Demonstration: ")
                .Append(WebUtility.HtmlEncode(demo))
                .Append("<br><span style='color:#c00000;'>")
                .Append(WebUtility.HtmlEncode(text))
                .Append("</span></li>");
        }
        return items.Length == 0 ? "" : "<b>" + UnitListHeading + "</b><br><br><ul>" + items + "</ul>";
    }

    /// <summary>The same unit list as plain text, or an empty string when there are no units.</summary>
    public static string BuildUnitListPlain(IEnumerable<(ProfilingUnitResult Unit, string Text)> units)
    {
        var items = new StringBuilder();
        foreach (var (unit, text) in units)
        {
            if (items.Length > 0) items.AppendLine();
            items.Append(unit.Code).Append(": ").Append(unit.Title).AppendLine()
                .Append("Experience: ").Append(FormatUnitPercent(unit.Experience))
                .Append(" | Demonstration: ").Append(FormatUnitPercent(unit.Demonstration)).AppendLine()
                .Append(text).AppendLine();
        }
        return items.Length == 0 ? "" : UnitListHeading + Environment.NewLine + Environment.NewLine + items.ToString().TrimEnd();
    }

    /// <summary>Prepends the Profiling Correspondence intro immediately before the units heading. Empty when there is no list.</summary>
    public static string WithCorrespondenceIntro(string unitList, bool html)
    {
        if (string.IsNullOrEmpty(unitList)) return "";
        return html ? UnitsIntroText + "<br>" + unitList : UnitsIntroText + Environment.NewLine + unitList;
    }

    public static bool LooksLikeHtml(string? body) =>
        !string.IsNullOrWhiteSpace(body) &&
        (body.Contains(UnitsToken, StringComparison.OrdinalIgnoreCase) ||
         body.IndexOf('<') >= 0);

    /// <summary>
    /// Puts the shared unit list into a body. When the email has the submit-cards paragraph and the
    /// Energy Safe Victoria paragraph, the list goes between them (a blank line, the Profiling Correspondence intro when requested,
    /// then the heading, a blank line, then the unit entries). Otherwise a [unitsRequiringImprovement] token is filled, or the
    /// list is placed before the sign-off. An empty list leaves the body wording unchanged (the token,
    /// if present, is removed).
    /// </summary>
    public static string InsertUnitList(string? body, IEnumerable<(ProfilingUnitResult Unit, string Text)> units, bool correspondenceIntro = false)
    {
        body ??= "";
        var listed = units as IReadOnlyList<(ProfilingUnitResult Unit, string Text)> ?? units.ToList();
        var html = LooksLikeHtml(body);
        var list = html ? BuildUnitListHtml(listed) : BuildUnitListPlain(listed);
        if (correspondenceIntro) list = WithCorrespondenceIntro(list, html);
        var hasToken = body.Contains(UnitsToken, StringComparison.OrdinalIgnoreCase);

        if (list.Length == 0)
        {
            if (hasToken) return EmptyTokenBlock.Replace(body, "");
            return body;
        }

        if (hasToken)
            return Regex.Replace(body, Regex.Escape(UnitsToken), _ => list, RegexOptions.IgnoreCase);

        if (TryInsertBetweenSubmitAndEsv(body, list, html, out var placed))
            return placed;

        if (html)
        {
            var m = SignOff.Match(body);
            return m.Success ? body.Insert(m.Index, "<br><br>" + list) : body + "<br><br>" + list;
        }
        return body.TrimEnd() + Environment.NewLine + Environment.NewLine + list;
    }

    public static bool TryInsertBetweenSubmitAndEsv(string body, string list, bool html, out string placed)
    {
        placed = body;
        if (string.IsNullOrEmpty(list)) return false;
        var submitAt = body.IndexOf(SubmitCardsLandmark, StringComparison.OrdinalIgnoreCase);
        if (submitAt < 0) return false;
        var afterSubmit = submitAt + SubmitCardsLandmark.Length;
        var esvAt = body.IndexOf(EsvLandmark, afterSubmit, StringComparison.OrdinalIgnoreCase);
        if (esvAt < 0) return false;
        var gap = html ? "<br><br>" + list + "<br><br>" : Environment.NewLine + Environment.NewLine + list + Environment.NewLine + Environment.NewLine;
        placed = body[..afterSubmit] + gap + body[esvAt..];
        return true;
    }

    /// <summary>Units to list: the same under-target, ticked-with-guidance rule as Email Profiling Correspondence.</summary>
    public static IReadOnlyList<(ProfilingUnitResult Unit, string Text)> ListedUnits(
        ProfilingSnapshot? snapshot,
        IEnumerable<ProfilingUnitSetting> settings,
        QualificationDefinition? qualification)
    {
        var q = qualification ?? Qualifications.Uee30820;
        if (snapshot is not { Loaded: true }) return Array.Empty<(ProfilingUnitResult, string)>();
        var titles = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var u in BuiltInDefaults.Units) titles[u.Code] = u.Title;
        foreach (var u in q.Units) titles[u.Code] = u.Title;
        var under = LeaGating.BelowThresholdUnitCodes(snapshot, null, q)
            .Select(code =>
            {
                titles.TryGetValue(code, out var title);
                snapshot.Units.TryGetValue(code, out var scores);
                return new ProfilingUnitResult(code, title ?? "", scores?.Experience, scores?.Demonstration);
            });
        return FilterUnits(under, settings, q);
    }

    /// <summary>13 Dec 2026 (Frank): the required profiling and units section of Training Contract Completion – Incomplete Profiling, in one
    /// piece: the required thresholds (core units 100%, elective units the qualification's elective minimum), the Profiling Correspondence
    /// units intro with the student's name, then the shared Units requiring improvement list (BuildUnitListHtml). "" when no unit is listed.</summary>
    public static string CompletionUnitsSectionHtml(string studentName, IEnumerable<(ProfilingUnitResult Unit, string Text)> units, QualificationDefinition? qualification)
    {
        var list = BuildUnitListHtml(units);
        if (list.Length == 0) return "";
        var q = qualification ?? Qualifications.Uee30820;
        var elective = q.ApplyTo(LeaThresholds.V32Defaults).DvMinimumPercent;
        static string Pct(double v) => ExemplarUnitProgressParser.WholePercent(v).ToString(CultureInfo.InvariantCulture) + "%";
        var name = WebUtility.HtmlEncode(string.IsNullOrWhiteSpace(studentName) ? "the student" : studentName.Trim());
        return "<p><b>" + RequiredProfilingHeading + "</b><br>" +
               "Core units:<br>Experience: 100% | Demonstration: 100%<br>" +
               "Elective units:<br>Experience: " + Pct(elective) + " | Demonstration: " + Pct(elective) + "</p>" +
               "<p>" + UnitsIntroText.Replace("[studentName]", name, StringComparison.Ordinal) + "</p>" +
               list;
    }

    public const string RequiredProfilingHeading = "Required profiling";

    /// <summary>13 Dec 2026: fictional units requiring improvement for SAMPLE and Demo: the first three built-in UEE30820 units that carry
    /// guidance, at made-up percentages under the 100% target, through the same ListedUnits rule as a real student.</summary>
    public static IReadOnlyList<(ProfilingUnitResult Unit, string Text)> SampleUnitsRequiringImprovement()
    {
        var q = Qualifications.Uee30820;
        var made = MergeUnitSettings(null, q).Where(u => u.Include && !string.IsNullOrWhiteSpace(u.Text) && u.Code.StartsWith("UEE", StringComparison.OrdinalIgnoreCase)).Take(3).Select(u => u.Code).ToList();
        double?[][] pct = [[62, 48], [80, null], [35, 20]];
        var scores = new Dictionary<string, UnitProfilingScores>(StringComparer.OrdinalIgnoreCase);
        foreach (var code in q.EffectiveCompletionOrder) scores[code] = new UnitProfilingScores(100, 100);   // every other unit at target
        for (var i = 0; i < made.Count; i++) scores[made[i]] = new UnitProfilingScores(pct[i][0], pct[i][1]);
        return ListedUnits(new ProfilingSnapshot { Loaded = true, Units = scores }, MergeUnitSettings(null, q), q);
    }

    private static readonly Regex EmptyTokenBlock = new(
        @"(?:<br\s*/?>\s*){0,2}(?:<(p|div)\b[^>]*>\s*)?\[unitsRequiringImprovement\](?:\s*</(?:p|div)>)?",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    private static readonly Regex SignOff = new(
        @"(?:<br\s*/?>\s*){0,2}(?:<(?:p|div)\b[^>]*>\s*)?(?:Kind regards|Regards)\b",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.RightToLeft);

    /// <summary>Renders the body for a student. The unit list is added before the sign-off when the token is missing.</summary>
    public static string BuildBodyHtml(
        string? templateBody,
        string givenName,
        string familyName,
        string studentId,
        string teacherName,
        DateTime date,
        IEnumerable<(ProfilingUnitResult Unit, string Text)> units)
    {
        var body = InsertUnitList(string.IsNullOrWhiteSpace(templateBody) ? DefaultBodyHtml : templateBody!, units, correspondenceIntro: true);

        var full = (givenName + " " + familyName).Trim();
        var enc = (string s) => WebUtility.HtmlEncode(s ?? "");
        return EmailPlaceholders.Apply(body, new[]
        {
            new KeyValuePair<string, string?>("[studentFirstname]", enc(givenName)),
            new KeyValuePair<string, string?>("[studentSurname]", enc(familyName)),
            new KeyValuePair<string, string?>("[studentName]", enc(full)),
            new KeyValuePair<string, string?>("[studentID]", enc(studentId)),
            new KeyValuePair<string, string?>("[TeacherName]", enc(teacherName)),
            new KeyValuePair<string, string?>("[Todaydate]", date.ToString("dd/MM/yyyy", CultureInfo.GetCultureInfo("en-AU")))
        });
    }

    public static string BuildSubject(string? templateSubject, string givenName, string familyName, string studentId, string teacherName, DateTime date)
    {
        var subject = string.IsNullOrWhiteSpace(templateSubject) ? DefaultSubject : templateSubject!;
        var full = (givenName + " " + familyName).Trim();
        return EmailPlaceholders.Apply(subject, new[]
        {
            new KeyValuePair<string, string?>("[studentFirstname]", givenName),
            new KeyValuePair<string, string?>("[studentSurname]", familyName),
            new KeyValuePair<string, string?>("[studentName]", full),
            new KeyValuePair<string, string?>("[studentID]", studentId),
            new KeyValuePair<string, string?>("[TeacherName]", teacherName),
            new KeyValuePair<string, string?>("[Todaydate]", date.ToString("dd/MM/yyyy", CultureInfo.GetCultureInfo("en-AU")))
        });
    }
}

/// <summary>4.0.0 Profiling attention (Frank, 6 Dec 2026 11:56am): one Profiling Correspondence email for a student. Shared by the single
/// Email Profiling button on the Student Unit Report and the bulk Create emails on Profiling attention, so both make exactly the same email.</summary>
public static class ProfilingCorrespondenceCompose
{
    /// <summary>The units under target with their titles, as the single button lists them.</summary>
    public static IReadOnlyList<ProfilingUnitResult> UnderTarget(ProfilingSnapshot? profiling, QualificationDefinition q)
    {
        var titles = BuiltInDefaults.Units.ToDictionary(u => u.Code, u => u.Title, StringComparer.OrdinalIgnoreCase);
        foreach (var unit in q.Units)
            if (!q.IsUee30820 || !titles.ContainsKey(unit.Code))
                titles[unit.Code] = unit.Title;
        return LeaGating.BelowThresholdUnitCodes(profiling, null, q)
            .Select(code =>
            {
                titles.TryGetValue(code, out var title);
                UnitProfilingScores? scores = null;
                profiling?.Units.TryGetValue(code, out scores);
                return new ProfilingUnitResult(code, title ?? "", scores?.Experience, scores?.Demonstration);
            })
            .ToArray();
    }

    public static (string Subject, string Html) Compose(ProfilingEmailTemplate template, IReadOnlyList<ProfilingUnitSetting> unitSettings, QualificationDefinition q,
        ProfilingSnapshot? profiling, string givenName, string familyName, string studentId, string teacherName, DateTime today)
    {
        var listed = ProfilingCorrespondence.FilterUnits(UnderTarget(profiling, q), unitSettings, q);
        var html = ProfilingCorrespondence.BuildBodyHtml(template.HtmlBody, givenName, familyName, studentId, teacherName, today, listed);
        var subject = ProfilingCorrespondence.BuildSubject(template.Subject, givenName, familyName, studentId, teacherName, today);
        return (subject, html);
    }

    /// <summary>The template and unit settings, or the defaults when they can't be read (as the single button does).</summary>
    public static async Task<(ProfilingEmailTemplate Template, IReadOnlyList<ProfilingUnitSetting> Units)> LoadAsync(ISiteStore store, QualificationDefinition q, CancellationToken ct)
    {
        try
        {
            return (await ProfilingCorrespondenceStore.LoadTemplateAsync(store, ct).ConfigureAwait(false),
                await ProfilingCorrespondenceStore.LoadUnitsAsync(store, q, ct).ConfigureAwait(false));
        }
        catch (Exception ex) when (ex is not (TimeoutException or OperationCanceledException))
        {
            return (ProfilingCorrespondence.DefaultTemplate(), ProfilingCorrespondence.DefaultUnitSettings(q));
        }
    }
}

/// <summary>Loads and saves the Profiling Correspondence template and unit settings in SAR_EmailTemplates (test-mode JSON or SharePoint).</summary>
public static class ProfilingCorrespondenceStore
{
    public static async Task<ProfilingEmailTemplate> LoadTemplateAsync(ISiteStore store, CancellationToken ct = default)
    {
        var row = await FindAsync(store, ProfilingCorrespondence.TemplateTitle, ct).ConfigureAwait(false);
        if (row is null) return ProfilingCorrespondence.DefaultTemplate();
        var subject = Text(row, "EmailSubject");
        var body = Text(row, "EmailBody");
        return new ProfilingEmailTemplate
        {
            Subject = string.IsNullOrWhiteSpace(subject) ? ProfilingCorrespondence.DefaultSubject : subject,
            HtmlBody = string.IsNullOrWhiteSpace(body) ? ProfilingCorrespondence.DefaultBodyHtml : body
        };
    }

    public static Task SaveTemplateAsync(ISiteStore store, ProfilingEmailTemplate template, CancellationToken ct = default) =>
        UpsertAsync(store, ProfilingCorrespondence.TemplateTitle, template.Subject ?? "", template.HtmlBody ?? "", ct);

    public static async Task<IReadOnlyList<ProfilingUnitSetting>> LoadUnitsAsync(ISiteStore store, CancellationToken ct = default)
    {
        var row = await FindAsync(store, ProfilingCorrespondence.UnitsTitle, ct).ConfigureAwait(false);
        return ProfilingCorrespondence.DeserializeUnits(row is null ? null : Text(row, "EmailBody"));
    }

    public static Task SaveUnitsAsync(ISiteStore store, IEnumerable<ProfilingUnitSetting> settings, CancellationToken ct = default) =>
        UpsertAsync(store, ProfilingCorrespondence.UnitsTitle, ProfilingCorrespondence.UnitsTitle,
            ProfilingCorrespondence.SerializeUnits(settings), ct);

    /// <summary>test18: unit ticks and text for one qualification (UEE30820 reads the test17 row).</summary>
    public static async Task<IReadOnlyList<ProfilingUnitSetting>> LoadUnitsAsync(ISiteStore store, QualificationDefinition qualification, CancellationToken ct = default)
    {
        var title = ProfilingCorrespondence.UnitsTitleFor(qualification.Code);
        var row = await FindAsync(store, title, ct).ConfigureAwait(false);
        return ProfilingCorrespondence.DeserializeUnits(row is null ? null : Text(row, "EmailBody"), qualification);
    }

    public static Task SaveUnitsAsync(ISiteStore store, QualificationDefinition qualification, IEnumerable<ProfilingUnitSetting> settings, CancellationToken ct = default)
    {
        var title = ProfilingCorrespondence.UnitsTitleFor(qualification.Code);
        return UpsertAsync(store, title, title, ProfilingCorrespondence.SerializeUnits(settings), ct);
    }

    private static async Task UpsertAsync(ISiteStore store, string title, string subject, string body, CancellationToken ct)
    {
        if (!await store.ExistsAsync(SharePointSchema.EmailTemplates, ct).ConfigureAwait(false))
        {
            var list = SharePointSchema.FindList(SharePointSchema.EmailTemplates)
                       ?? throw new InvalidOperationException("SAR_EmailTemplates is not in the schema.");
            await store.CreateListAsync(list, ct).ConfigureAwait(false);
        }
        var fields = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["Title"] = title,
            ["EmailSubject"] = subject,
            ["EmailBody"] = body,
            ["EmailCc"] = ""
        };
        var existing = await FindAsync(store, title, ct).ConfigureAwait(false);
        if (existing is not null && existing.TryGetValue("ID", out var id) && id is not null)
            await store.UpdateItemFieldsAsync(SharePointSchema.EmailTemplates, id, fields, ct).ConfigureAwait(false);
        else
            await store.AddItemsAsync(SharePointSchema.EmailTemplates, new[] { fields }, ct).ConfigureAwait(false);
    }

    private static async Task<IReadOnlyDictionary<string, object?>?> FindAsync(ISiteStore store, string title, CancellationToken ct)
    {
        try
        {
            if (!await store.ExistsAsync(SharePointSchema.EmailTemplates, ct).ConfigureAwait(false)) return null;
            var items = await store.GetItemsAsync(SharePointSchema.EmailTemplates, ct).ConfigureAwait(false);
            return items.FirstOrDefault(r => string.Equals(Text(r, "Title"), title, StringComparison.OrdinalIgnoreCase));
        }
        catch
        {
            return null;
        }
    }

    private static string Text(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) ? value?.ToString()?.Trim() ?? "" : "";
}
