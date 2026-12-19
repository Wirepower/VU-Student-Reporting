namespace VUSR.SharePoint.Core;

public sealed record BuiltInEmailTemplate(string Subject, string Body, string Help);

public sealed record BuiltInUnit(string Code, string Title, string ExceptionReport);

public sealed record BuiltInEmailSetting(string SendTo, string EmailAddress);

public sealed record BuiltInTeacher(
    string FullName,
    string ENumber,
    string Email,
    string ContactNumber,
    string Department,
    string HighestCertificateTaught,
    string Position);

/// <summary>
/// Built-in first-run defaults for Email Templates, the UEE30820 unit catalogue,
/// Email Settings and Teacher List. Loaded from embedded CSV resources (not student data).
/// </summary>
public static class BuiltInDefaults
{
    public static IReadOnlyList<BuiltInEmailTemplate> EmailTemplates { get; }
    public static IReadOnlyList<BuiltInUnit> Units { get; }
    public static IReadOnlyList<BuiltInEmailSetting> EmailSettings { get; }
    /// <summary>7.0.0 (Frank Offer, one teacher list): always empty. Electrotechnology Hub's Teacher Management is the only teacher list.
    /// The test18 Defaults/TeacherList.csv is removed and nothing seeds SAR_TeacherList.</summary>
    public static IReadOnlyList<BuiltInTeacher> Teachers { get; }

    static BuiltInDefaults()
    {
        EmailTemplates = ReadTemplates();
        Units = ReadUnits();
        EmailSettings = ReadSettings();
        Teachers = [];
    }

    public static BuiltInEmailTemplate? FindTemplate(string? subject)
    {
        if (string.IsNullOrWhiteSpace(subject)) return null;
        return EmailTemplates.FirstOrDefault(t =>
            string.Equals(t.Subject, subject.Trim(), StringComparison.OrdinalIgnoreCase));
    }

    public static IReadOnlyList<SeedItem> EmailTemplateSeeds() =>
        EmailTemplates.Select(t => Item(
            ("Title", t.Subject),
            ("EmailSubject", t.Subject),
            ("EmailBody", t.Body),
            ("EmailHelp", t.Help))).ToArray();

    public static IReadOnlyList<SeedItem> UnitSeeds() =>
        Units.Select(u => Item(
            ("Title", u.Code),
            ("Unit_Code", u.Code),
            ("Unit_Title", u.Title),
            ("ExceptionReport", u.ExceptionReport))).ToArray();

    public static IReadOnlyList<SeedItem> EmailSettingSeeds() =>
        EmailSettings.Select(s => Item(
            ("Title", s.SendTo),
            ("SendTo", s.SendTo),
            ("EmailAddress", s.EmailAddress))).ToArray();

    public static IReadOnlyList<SeedItem> TeacherSeeds() =>
        Teachers.Select(s => Item(
            ("Title", s.ENumber),
            ("Teacher_Full_Name", s.FullName),
            ("E_Number", s.ENumber),
            ("Email", s.Email),
            ("Contact_Number", s.ContactNumber),
            ("Teams_Phone_Number", ""),
            ("Department", s.Department),
            ("Highest_Certificate_Taught", s.HighestCertificateTaught),
            ("Position", s.Position))).ToArray();

    public static IReadOnlyList<(string Code, string Title)> UnitCatalogue() =>
        SharePointSchema.UnitCodes
            .Select(code =>
            {
                var unit = Units.FirstOrDefault(u =>
                    string.Equals(u.Code, code, StringComparison.OrdinalIgnoreCase));
                return (code, unit?.Title ?? "");
            })
            .ToArray();

    /// <summary>
    /// Replaces one stored template with the built-in default for that subject.
    /// Returns false when there is no built-in default (for example a custom subject).
    /// </summary>
    public static async Task<bool> RestoreTemplateAsync(
        ISiteStore store,
        string subject,
        CancellationToken cancellationToken = default)
    {
        var builtIn = FindTemplate(subject);
        if (builtIn is null) return false;

        var items = await store.GetItemsAsync(SharePointSchema.EmailTemplates, cancellationToken).ConfigureAwait(false);
        var fields = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["Title"] = builtIn.Subject,
            ["EmailSubject"] = builtIn.Subject,
            ["EmailBody"] = builtIn.Body,
            ["EmailHelp"] = builtIn.Help
        };
        var row = items.FirstOrDefault(r =>
            string.Equals(Text(r, "EmailSubject"), subject.Trim(), StringComparison.OrdinalIgnoreCase));
        if (row is not null && row.TryGetValue("ID", out var id) && id is not null)
            await store.UpdateItemFieldsAsync(SharePointSchema.EmailTemplates, id, fields, cancellationToken).ConfigureAwait(false);
        else
            await store.AddItemsAsync(SharePointSchema.EmailTemplates, new[] { fields }, cancellationToken).ConfigureAwait(false);
        return true;
    }

    private static IReadOnlyList<BuiltInEmailTemplate> ReadTemplates()
    {
        var rows = ReadResource("EmailTemplates.csv");
        var map = HeaderMap(rows);
        Require(map, "EmailSubject", "EmailTemplates.csv");
        Require(map, "EmailBody", "EmailTemplates.csv");
        Require(map, "EmailHelp", "EmailTemplates.csv");
        var list = new List<BuiltInEmailTemplate>();
        foreach (var raw in DataRows(rows))
        {
            var subject = Cell(raw, map["EmailSubject"]);
            if (string.IsNullOrWhiteSpace(subject)) continue;
            list.Add(new BuiltInEmailTemplate(subject, Cell(raw, map["EmailBody"]), Cell(raw, map["EmailHelp"])));
        }
        if (list.Count == 0)
            throw new InvalidOperationException("The built-in EmailTemplates defaults are empty.");
        return list;
    }

    private static IReadOnlyList<BuiltInUnit> ReadUnits()
    {
        var rows = ReadResource("UEE30820units.csv");
        var map = HeaderMap(rows);
        Require(map, "Unit_Code", "UEE30820units.csv");
        Require(map, "Unit_Title", "UEE30820units.csv");
        var exceptionIdx = map.TryGetValue("ExceptionReport", out var ei) ? ei : -1;
        var list = new List<BuiltInUnit>();
        foreach (var raw in DataRows(rows))
        {
            var code = Cell(raw, map["Unit_Code"]).Replace("\u00A0", " ").Trim();
            if (code.Length == 0) continue;
            list.Add(new BuiltInUnit(
                code,
                Cell(raw, map["Unit_Title"]),
                exceptionIdx >= 0 ? Cell(raw, exceptionIdx) : ""));
        }
        if (list.Count == 0)
            throw new InvalidOperationException("The built-in unit catalogue defaults are empty.");
        return list;
    }

    private static IReadOnlyList<BuiltInEmailSetting> ReadSettings()
    {
        var rows = ReadResource("EmailSettings.csv");
        var map = HeaderMap(rows);
        Require(map, "SendTo", "EmailSettings.csv");
        Require(map, "EmailAddress", "EmailSettings.csv");
        var list = new List<BuiltInEmailSetting>();
        foreach (var raw in DataRows(rows))
        {
            var sendTo = Cell(raw, map["SendTo"]);
            if (string.IsNullOrWhiteSpace(sendTo)) continue;
            // EHA-63 (Frank, 5 Dec 2026): the organisation addresses come only from the VU installer (presets.json SrEmailAdmin, SrEmailApptrain,
            // SrEmailTrades, the same addresses as before). The shared defaults file holds none, so the generic build seeds blank addresses.
            var address = Cell(raw, map["EmailAddress"]);
            if (string.IsNullOrWhiteSpace(address)) address = OrgPresets.Get("SrEmail" + sendTo.Trim());
            list.Add(new BuiltInEmailSetting(sendTo, address));
        }
        if (list.Count == 0)
            throw new InvalidOperationException("The built-in EmailSettings defaults are empty.");
        return list;
    }

    private static IReadOnlyList<IReadOnlyList<object?>> ReadResource(string fileName)
    {
        var assembly = typeof(BuiltInDefaults).Assembly;
        var name = "VUSR.SharePoint.Core.Defaults." + fileName;
        using var stream = assembly.GetManifestResourceStream(name)
            ?? throw new InvalidOperationException("The built-in default resource '" + fileName + "' was not found.");
        return CsvParser.Read(stream);
    }

    private static Dictionary<string, int> HeaderMap(IReadOnlyList<IReadOnlyList<object?>> rows)
    {
        var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        if (rows.Count == 0) return map;
        var header = rows[0];
        for (var i = 0; i < header.Count; i++)
        {
            var name = header[i]?.ToString()?.Trim() ?? "";
            if (name.Length == 0 || map.ContainsKey(name)) continue;
            map[name] = i;
        }
        return map;
    }

    private static IEnumerable<IReadOnlyList<object?>> DataRows(IReadOnlyList<IReadOnlyList<object?>> rows)
    {
        for (var i = 1; i < rows.Count; i++)
            yield return rows[i];
    }

    private static void Require(IReadOnlyDictionary<string, int> map, string header, string file)
    {
        if (!map.ContainsKey(header))
            throw new InvalidOperationException("The built-in default '" + file + "' is missing the " + header + " column.");
    }

    private static string Cell(IReadOnlyList<object?> row, int index)
    {
        if (index < 0 || index >= row.Count || row[index] is null) return "";
        return row[index]!.ToString() ?? "";
    }

    private static SeedItem Item(params (string Key, object? Value)[] fields) =>
        new(fields.ToDictionary(f => f.Key, f => f.Value, StringComparer.OrdinalIgnoreCase));

    private static string Text(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) && value is not null ? value.ToString()?.Trim() ?? "" : "";
}
