namespace VUSR.SharePoint.Core;

/// <summary>Teachers tab grid columns and the New option, matching V3.2's SQL Teachers settings.</summary>
public static class TeacherDirectory
{
    public const string NewOption = "New";

    public static readonly (string Key, string Header)[] GridColumns =
    {
        ("Teacher_Full_Name", "Full name"),
        ("E_Number", "E_Number"),
        ("Email", "Email"),
        ("Contact_Number", "Personal contact"),
        ("Teams_Phone_Number", "VU Teams phone"),
        ("Department", "Department"),
        ("Highest_Certificate_Taught", "Highest cert"),
        ("Position", "Position")
    };

    public static bool IsNewOption(string? text) =>
        string.Equals((text ?? "").Trim(), NewOption, StringComparison.OrdinalIgnoreCase);

    public static string ExistingLabel(IReadOnlyDictionary<string, object?> row) =>
        Text(row, "E_Number") + " — " + Text(row, "Teacher_Full_Name");

    public static string Text(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) && value is not null ? value.ToString()?.Trim() ?? "" : "";

    public static IReadOnlyList<IReadOnlyDictionary<string, object?>> Ordered(
        IEnumerable<IReadOnlyDictionary<string, object?>> rows) =>
        rows.OrderBy(r => Text(r, "Teacher_Full_Name"), StringComparer.OrdinalIgnoreCase)
            .ThenBy(r => Text(r, "E_Number"), StringComparer.OrdinalIgnoreCase)
            .ToList();

    public static IReadOnlyList<string> GridValues(IReadOnlyDictionary<string, object?> row) =>
        GridColumns.Select(col => Text(row, col.Key)).ToList();

    /// <summary>Exact V3.2 Settings.Designer ComboBox1 items (Department).</summary>
    public static readonly string[] Departments = { "Electrotechnology", "Engineering" };

    /// <summary>Exact V3.2 Settings.Designer ComboBox2 items (Highest Certificate Taught).</summary>
    public static readonly string[] Certificates =
    {
        "Certificate II", "Certificate III", "Certificate IV", "Diploma", "Advanced Diploma"
    };

    /// <summary>
    /// Exact V3.2 Settings.Designer ComboBox3 items (Position), including the trailing
    /// space on "Manager " and the "Administator" spelling.
    /// </summary>
    public static readonly string[] Positions = { "Teacher", "Senior Educator", "Manager ", "Administator" };

    /// <summary>V3.2 leaves these as the default editable DropDown, not DropDownList.</summary>
    public const bool FieldsAreEditable = true;

    public static string? MatchListItem(IReadOnlyList<string> standard, string? value)
    {
        if (standard is null) throw new ArgumentNullException(nameof(standard));
        if (string.IsNullOrWhiteSpace(value)) return null;
        var exact = standard.FirstOrDefault(item => item == value);
        if (exact is not null) return exact;
        return standard.FirstOrDefault(item =>
            string.Equals(item.Trim(), value.Trim(), StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Standard items, plus a stored value that is not in the list so it stays visible.</summary>
    public static IReadOnlyList<string> ComboItems(IReadOnlyList<string> standard, string? value)
    {
        if (standard is null) throw new ArgumentNullException(nameof(standard));
        if (string.IsNullOrWhiteSpace(value) || MatchListItem(standard, value) is not null)
            return standard;
        return standard.Append(value.Trim()).ToList();
    }

    /// <summary>Text to show: the matching list item, or the existing value if it is not in the list.</summary>
    public static string ComboText(IReadOnlyList<string> standard, string? value)
    {
        if (string.IsNullOrWhiteSpace(value)) return "";
        return MatchListItem(standard, value) ?? value.Trim();
    }
}
