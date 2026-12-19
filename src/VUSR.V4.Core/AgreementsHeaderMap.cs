namespace VUSR.SharePoint.Core;

/// <summary>
/// Explicit raw-export to friendly-name map for the agreements workbook.
/// Mapping is by header name, never by column position. File names are ignored.
/// </summary>
public static class AgreementsHeaderMap
{
    /// <summary>Raw sample header (uppercase/underscore style) → v3.2 / list display name.</summary>
    public static readonly IReadOnlyDictionary<string, string> RawToFriendly =
        new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["AGREEMENT_ID"] = "Agreement ID",
            ["STUDENT_ID"] = "Student ID",
            ["STU_GIVEN_NAME"] = "Student Given Name",
            ["STU_FAMILY_NAME"] = "Student Family Name",
            ["EPSILON_START_DATE"] = "Epsilon Start Date",
            ["EPSILON_END_DATE"] = "Epsilon End Date",
            ["STU_PERS_EMAIL"] = "Student Personal Email",
            ["STU_MOBILE_PH"] = "Student Personal Mobile",
            ["EMP_SURNAME"] = "Employer Surname",
            ["EMP_GIVEN_NM"] = "Employer Given Name",
            ["EMP_CNT_PH"] = "Employer Contact Phone",
            ["EMPLOYER_EMAIL"] = "Employer Email",
            ["AGREEMENT_CAT"] = "Agreement Category",
            ["COURSE_CD"] = "Course",
            ["COURSE_TITLE"] = "Course Title",
            ["COURSE_STATUS"] = "Course Status",
            ["LOCATION"] = "Course Location",
            ["BLOCK_GROUP_CD"] = "Block Group Code",
            ["AGREEMENT_STATUS"] = "Agreement Status",
            ["AGREEMENT_TASK"] = "Agreement Task",
            ["EMPLOYER_NAME"] = "Employer Name",
            ["EMPLOYERABN"] = "Employer ABN",
            ["SCHOOL_NAME"] = "School Name",
            ["SCHOOL_EMAIL"] = "School Email",
            ["ORG_UNIT"] = "Org Unit",
            ["AGREEMENT_NAME"] = "Agreement Name",
            ["AGREEMENT_TYP_CODE"] = "Agreement Type Code",
            ["TRAINING_PLAN_GENERATED"] = "Training Plan Generated",
            ["SIGNED_TRAIN_PLAN_UPLD"] = "Signed Training Plan Uploaded",
            ["UNITS_EMPLOY_SIGNOFF"] = "Units for Employer Sign off",
            ["PROGRESS_REPORT_GEN"] = "Progress Report Generated",
            ["SIGNED_PROG_REP_UPLD"] = "Signed Progress Report Uploaded",
            ["ALL_UNITS_RESULTED"] = "All Units Resulted?",
            ["ALL_UNITS_VERIFIED"] = "All Units Verified?",
            ["NUMBER_UNITS_COMP"] = "Number Units Completed",
            ["COURSE_HOURS_COMPLETED"] = "Course Hours Completed",
            ["ANY_SANCTIONS"] = "Any Sanctions",
            ["COMPL_TRNG_PLAN_GEN"] = "Completion Training Plan Generated",
            ["SIGN_COMPL_TRNG_PLAN_UPLD"] = "Signed Completion Training Plan Uploaded",
            ["DEP_EMAIL"] = "Department Email",
            ["STU_VU_EMAIL"] = "Student VU Email",
            ["ACTUAL_START_DATE"] = "Actual Start Date",
            ["ACTUAL_END_DATE"] = "Actual End Date",
            ["AGE_OF_AGREEMENT"] = "Age of Agreement",
            ["APPRENT_CLIENT_ID"] = "Apprenticeship Client ID"
        };

    public static readonly HashSet<string> IgnoredRawHeaders = new(StringComparer.OrdinalIgnoreCase)
    {
        "__md5Row"
    };

    /// <summary>Workbook columns. <see cref="AgreementsRetention.FieldName"/> is stored on the row and is not required in the file.</summary>
    public static IReadOnlyList<string> FriendlyRequired { get; } =
        SharePointSchema.BuildAgreementsColumns()
            .Select(c => c.DisplayName)
            .Where(name => !string.Equals(name, AgreementsRetention.FieldName, StringComparison.OrdinalIgnoreCase))
            .ToArray();

    public static string? ToFriendly(string header)
    {
        var trimmed = StudentId.StripBom(header).Trim();
        if (string.IsNullOrEmpty(trimmed)) return null;
        if (IgnoredRawHeaders.Contains(trimmed)) return null;
        if (RawToFriendly.TryGetValue(trimmed, out var friendly)) return friendly;
        if (FriendlyRequired.Contains(trimmed, StringComparer.OrdinalIgnoreCase)) return trimmed;
        return null;
    }

    public static IReadOnlyList<string> UnmappedHeaders(IEnumerable<string> headers) =>
        headers
            .Select(h => StudentId.StripBom(h).Trim())
            .Where(h => h.Length > 0 && ToFriendly(h) is null && !IgnoredRawHeaders.Contains(h))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
}
