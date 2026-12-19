using System.Globalization;

namespace VUSR.SharePoint.Core;

/// <summary>
/// Built-in fake test student used by v3.2 EnsureFrankTestRow (Student ID 3635697, block UEE30820_TEST).
/// Setup and test mode create the Agreements and StudentLogs rows when they are missing.
/// The StudentLogs row is seeded with every unit tick on. An existing test-student log
/// that still has no ticks is updated the same way; ticks a user has already changed are left alone.
/// </summary>
public static class FrankTestStudent
{
    public const string StudentIdValue = "3635697";
    public const string BlockGroupCode = "UEE30820_TEST";
    public const string GivenName = "Frank";
    public const string FamilyName = "Offer";
    public const string PersonalEmail = "Frank@email.com.au";
    public const string EmployerEmail = "PeterS@EmployerEmail.com.au";
    /// <summary>EHA-63 (Frank, 5 Dec 2026): the test student's organisation and department emails come only from the VU installer
    /// (presets.json TestStudentEmail, TestStudentDepartmentEmail, the same addresses as before). Fictional in the generic build.</summary>
    public static string OrganisationEmail => OrgPresets.Get(OrgPresets.TestStudentEmail) is { Length: > 0 } v ? v : "test.student@example.invalid";
    public static string DepartmentEmail => OrgPresets.Get(OrgPresets.TestStudentDepartmentEmail) is { Length: > 0 } v ? v : "department@example.invalid";
    public const string Address = "1 Test Street, Sunshine, VIC, 3020";

    public static bool IsTestStudent(string? studentId, string? blockGroupCode = null) =>
        StudentId.Normalize(studentId) == StudentIdValue ||
        string.Equals(blockGroupCode, BlockGroupCode, StringComparison.OrdinalIgnoreCase);

    public static bool RowIsTestStudent(IReadOnlyDictionary<string, object?> row)
    {
        var sid = StudentId.Normalize(Get(row, "Student ID"));
        if (sid.Length == 0) sid = StudentId.Normalize(Get(row, "StudentID"));
        return IsTestStudent(sid, Get(row, "Block Group Code"));
    }

    public static Dictionary<string, object?> CreateAgreementsRow() =>
        new(StringComparer.OrdinalIgnoreCase)
        {
            ["Title"] = StudentIdValue,
            ["Agreement ID"] = "1234",
            ["Student ID"] = StudentIdValue,
            ["Student Given Name"] = GivenName,
            ["Student Family Name"] = FamilyName,
            ["Epsilon Start Date"] = new DateTime(2021, 12, 7),
            ["Epsilon End Date"] = new DateTime(2025, 12, 5), // year-ok: V3.2 built-in test student
            ["Student Personal Email"] = PersonalEmail,
            ["Student Personal Mobile"] = 412345678.0d,
            ["Employer Surname"] = "Smith",
            ["Employer Given Name"] = "Peter",
            ["Employer Contact Phone"] = "039123456",
            ["Employer Email"] = EmployerEmail,
            ["Agreement Category"] = "Apprentice",
            ["Course"] = "UEE30820",
            ["Course Title"] = "Certificate III in Electrotechnology Electrician",
            ["Course Status"] = "Admitted",
            ["Course Location"] = "Sunshine",
            ["Block Group Code"] = BlockGroupCode,
            ["Agreement Status"] = "Active",
            ["Agreement Task"] = "Manage Obligations",
            ["Employer Name"] = "Electrical Business Name Pty Ltd (1234)",
            ["Employer ABN"] = "12345678899",
            ["School Name"] = "N/A",
            ["School Email"] = "N/A",
            ["Org Unit"] = "Engineering and Electrotechnology",
            ["Agreement Name"] = "Peter Smith - 1234567-12345345",
            ["Agreement Type Code"] = "APP-FT",
            ["Training Plan Generated"] = new DateTime(2024, 4, 8).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), // year-ok: V3.2 built-in test student
            ["Signed Training Plan Uploaded"] = new DateTime(2024, 4, 16).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), // year-ok: V3.2 built-in test student
            ["Units for Employer Sign off"] = "1",
            ["Progress Report Generated"] = new DateTime(2024, 3, 6).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), // year-ok: V3.2 built-in test student
            ["Signed Progress Report Uploaded"] = new DateTime(2024, 4, 10).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), // year-ok: V3.2 built-in test student
            ["All Units Resulted?"] = "Y",
            ["All Units Verified?"] = "Y",
            ["Number Units Completed"] = 29.0d,
            ["Course Hours Completed"] = 1150.0d,
            ["Any Sanctions"] = "N",
            ["Completion Training Plan Generated"] = new DateTime(2023, 1, 18).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), // year-ok: V3.2 built-in test student
            ["Signed Completion Training Plan Uploaded"] = new DateTime(2023, 2, 28).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), // year-ok: V3.2 built-in test student
            ["Department Email"] = DepartmentEmail,
            ["Student VU Email"] = OrganisationEmail,
            ["Actual Start Date"] = new DateTime(2019, 7, 19),
            ["Actual End Date"] = new DateTime(2023, 2, 28), // year-ok: V3.2 built-in test student
            ["Age of Agreement"] = 710.0d,
            ["Apprenticeship Client ID"] = "1234567890"
        };

    public static Dictionary<string, object?> CreateStudentLogsRow()
    {
        var row = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["Title"] = StudentIdValue,
            ["Student ID"] = StudentIdValue,
            ["StudentAddress"] = Address,
            ["Absent"] = 1,
            ["Late Arrival"] = 1,
            ["Early Departure"] = 0,
            ["Yearly_Absent"] = 2,
            ["Yearly_Late_Arrival"] = 1,
            ["Yearly_Early_Departure"] = 0
        };
        foreach (var kv in AllUnitTickFields())
            row[kv.Key] = kv.Value;
        return row;
    }

    public static Dictionary<string, object?> AllUnitTickFields()
    {
        var fields = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        foreach (var code in SharePointSchema.UnitCodes)
            fields[code] = 1;
        return fields;
    }

    public static bool HasAnyUnitTick(IReadOnlyDictionary<string, object?> row) =>
        SharePointSchema.UnitCodes.Any(code =>
            StudentId.IsTruthyFlag(row.TryGetValue(code, out var value) ? value : null));

    public static bool AllUnitTicksSet(IReadOnlyDictionary<string, object?> row) =>
        SharePointSchema.UnitCodes.All(code =>
            StudentId.IsTruthyFlag(row.TryGetValue(code, out var value) ? value : null));

    /// <summary>
    /// Adds the test student to Agreements and StudentLogs when missing.
    /// Existing rows are left unchanged. Returns a short log line, or null if nothing was added.
    /// </summary>
    public static async Task<string?> EnsureInStoreAsync(ISiteStore store, CancellationToken cancellationToken = default)
    {
        var added = new List<string>();

        if (await store.ExistsAsync(SharePointSchema.AgreementsDetails, cancellationToken).ConfigureAwait(false))
        {
            var rows = await store.GetItemsAsync(SharePointSchema.AgreementsDetails, cancellationToken).ConfigureAwait(false);
            if (!rows.Any(RowIsTestStudent))
            {
                await store.AddItemsAsync(SharePointSchema.AgreementsDetails, new[] { CreateAgreementsRow() }, cancellationToken).ConfigureAwait(false);
                added.Add(SharePointSchema.AgreementsDetails);
            }
        }

        if (await store.ExistsAsync(SharePointSchema.StudentLogs, cancellationToken).ConfigureAwait(false))
        {
            var rows = await store.GetItemsAsync(SharePointSchema.StudentLogs, cancellationToken).ConfigureAwait(false);
            var log = rows.FirstOrDefault(r => StudentId.Normalize(Get(r, "Student ID")) == StudentIdValue);
            if (log is null)
            {
                await store.AddItemsAsync(SharePointSchema.StudentLogs, new[] { CreateStudentLogsRow() }, cancellationToken).ConfigureAwait(false);
                added.Add(SharePointSchema.StudentLogs);
            }
            else if (!HasAnyUnitTick(log) && log.TryGetValue("ID", out var id) && id is not null)
            {
                await store.UpdateItemFieldsAsync(SharePointSchema.StudentLogs, id, AllUnitTickFields(), cancellationToken).ConfigureAwait(false);
                added.Add("unit ticks on the existing test student (none were ticked yet)");
            }
        }

        if (added.Count == 0) return null;
        if (added.Count == 1 && added[0].StartsWith("unit ticks", StringComparison.Ordinal))
            return "Set all unit ticks on the built-in test student (block UEE30820_TEST) because none were ticked yet.";
        return "Added the built-in test student (block UEE30820_TEST) to " + string.Join(" and ", added) + ".";
    }

    private static string Get(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) && value is not null ? value.ToString()?.Trim() ?? "" : "";
}
