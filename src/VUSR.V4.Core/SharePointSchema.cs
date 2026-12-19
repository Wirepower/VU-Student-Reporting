namespace VUSR.SharePoint.Core;

/// <summary>
/// Single easy-to-edit definition of every SharePoint list, library, column and first-run seed.
/// Change this class when the schema needs to change — do not scatter column names through the UI.
/// </summary>
public static class SharePointSchema
{
    public const string ListPrefix = "SAR_";
    public const string AgreementsDetails = "SAR_AgreementsDetails";
    public const string StudentLogs = "SAR_StudentLogs";
    public const string StudentUnitsDatabase = "SAR_StudentUnitsDatabase";
    public const string TeacherList = "SAR_TeacherList";
    public const string EmailSettings = "SAR_EmailSettings";
    public const string EmailTemplates = "SAR_EmailTemplates";
    public const string Updates = "SAR_Updates";
    public const string StudentEmploymentStatus = "SAR_StudentEmploymentStatus";
    public const string Uee30820Units = "SAR_UEE30820units";
    public const string ElectricalResit = "SAR_ElectricalResit";
    public const string ExemplarProfilingStudentDb = "SAR_ExemplarProfilingStudentDB";
    public const string Owners = "SAR_Owners";
    public const string Settings = "SAR_Settings";
    public const string Qualifications = "SAR_Qualifications";
    public const string StudentUnitFlags = "SAR_StudentUnitFlags";
    public const string AssetsLibrary = "SAR_Assets";
    public const string ImportsLibrary = "SAR_Imports";
    public const string LeaFormsLibrary = "SAR_LeaForms";
    public const string SignatureFilePrefix = "email-signature";
    public const string LogoFilePrefix = VuLogo.FilePrefix;
    public const string ImportedSignatureFileName = EmailSignature.HtmlFileName;

    /// <summary>
    /// Columns the later Unit Report import must read. These are the only columns v3.2 uses
    /// from the weekly or monthly workbook. Everything else (block group, names, unit title,
    /// enrolment date, attempt, address lines 2 and 3, LLN scores, and the Search Criteria sheet)
    /// is ignored. Grade and status are used only to filter rows; staging stores Student ID + units.
    /// Address fields are written onto StudentLogs.StudentAddress, not as extra staging columns.
    /// </summary>
    public static readonly string[] UnitReportUsedColumns =
    {
        "Student ID",
        "Study Package Code",
        "Grade Code",
        "Student Study Package Status",
        "Contact Student Address Line 1",
        "Contact Suburb/Town",
        "Contact State",
        "Contact Postcode"
    };

    /// <summary>Unit codes used as Yes/No flags on StudentLogs, in teacher UI order.</summary>
    public static readonly string[] UnitCodes =
    {
        "UEECO0023", "UEECD0007", "UEECD0019", "UEECD0020", "UEECD0051",
        "UEECD0046", "UEECD0044", "UEEEL0021", "UEEEL0019", "UEERE0001",
        "UEEEL0023", "UEEEL0020", "UEEEL0025", "UEEEL0024", "UEEEL0008",
        "UEEEL0009", "UEEEL0010", "UEEDV0005", "UEEDV0008", "UEEEL0003",
        "UEEEL0018", "UEEEL0005", "UEECD0016", "UEEEL0047", "HLTAID009",
        "UETDRRF004", "UEEEL0012", "UEEEL0014", "UEEEL0039"
    };

    public static readonly string[] DefaultEmailSubjects =
    {
        "Student Term Progress Report",
        "2 Week Intention Letter",
        "4 Week Intention Letter",
        "Course Withdraw Notice",
        "Student Behaviour Notice",
        "Overdue Fees - Warning",
        "Overdue Fees - Sanction",
        "Unit Withdraw Notice",
        "Absent Notice",
        "Late Arrival Notice",
        "Early Departure Notice",
        "Sent Back to Work Notice",
        "Student Unit Report",
        "Student Investigation",
        "Class Commencement Reminder",
        "Yearly Student Report",
        "Exemplar Profiling Outstanding Alert"
    };

    // 3.0.0 rebuild: Lists and RequiredTitles are built on first use, not in the static constructor. The Qualifications seed reads
    // Qualifications.Uee30820, which reads UnitCodes here, so building them in the constructor failed when Uee30820 was used first.
    static readonly Lazy<IReadOnlyList<ListDefinition>> _lists = new(BuildLists);
    public static IReadOnlyList<ListDefinition> Lists => _lists.Value;
    public static IReadOnlyList<LibraryDefinition> Libraries { get; }
    public static IReadOnlyList<string> RequiredTitles => Lists.Select(l => l.Title).Concat(Libraries.Select(l => l.Title)).ToArray();

    /// <summary>7.0.0 (inside Electrotechnology Hub): lists the Timetable provides from its own data, so its one SharePoint setup does not create
    /// them. SAR_TeacherList is Teacher Management. SAR_Owners is User Management and Access (Owner, Manager, Admin with Full access).</summary>
    public static readonly IReadOnlyCollection<string> ProvidedByVuTimetable = new[] { TeacherList, Owners };
    /// <summary>7.0.0: SAR_Qualifications columns added by the Electrotechnology Resit merge (one qualifications list).</summary>
    public const string ResitClassGroupSuffixField = "ResitClassGroupSuffix", ResitAbbreviationRulesField = "ResitAbbreviationRules";

    static SharePointSchema()
    {
        // Assigned here so seed helpers can use built-in defaults after UnitCodes / DefaultEmailSubjects initialise.
        Libraries = new[]
        {
            new LibraryDefinition(AssetsLibrary, "Email signature image, optional custom VU logo, and optional LEA letter output."),
            new LibraryDefinition(ImportsLibrary, "Drop zone for the weekly or monthly Agreements and Unit Report workbooks. The later import step picks the latest file of each type from here. In Offline test mode a local folder stands in for this library."),
            new LibraryDefinition(LeaFormsLibrary, "Authority to Sit PDFs uploaded from Generate / Email Authority. Check / Set up creates the library and the LEA Authorisation Forms folder if they are missing, and reuses them if they already exist.")
        };
    }

    public static ListDefinition? FindList(string title) =>
        Lists.FirstOrDefault(l => string.Equals(l.Title, title, StringComparison.OrdinalIgnoreCase));

    public static LibraryDefinition? FindLibrary(string title) =>
        Libraries.FirstOrDefault(l => string.Equals(l.Title, title, StringComparison.OrdinalIgnoreCase));

    private static IReadOnlyList<ListDefinition> BuildLists() => new[]
    {
        new ListDefinition(
            AgreementsDetails,
            "Student roster. Owner replaces this from the agreements Excel file.",
            BuildAgreementsColumns()),

        new ListDefinition(
            StudentLogs,
            "Per-student operational state, including attendance counters and unit completion flags.",
            BuildStudentLogsColumns()),

        new ListDefinition(
            StudentUnitsDatabase,
            "Staging list used only during the Unit Report import. v3.2 stores just Student ID and units (from Study Package Code). Grade Code and Student Study Package Status are used to filter rows and are not stored here.",
            new[]
            {
                Col("Student ID", ColumnType.Text, indexed: true, excel: "Student ID"),
                Col("units", ColumnType.Note, excel: "Study Package Code")
            }),

        new ListDefinition(
            TeacherList,
            "Teachers available in the teacher dropdown.",
            new[]
            {
                Col("Teacher_Full_Name", ColumnType.Text),
                Col("E_Number", ColumnType.Text, indexed: true),
                Col("Email", ColumnType.Text),
                Col("Contact_Number", ColumnType.Text),
                Col("Teams_Phone_Number", ColumnType.Text),
                Col("Department", ColumnType.Text),
                Col("Highest_Certificate_Taught", ColumnType.Text),
                Col("Position", ColumnType.Text)
            },
            SeedTeachers()),

        new ListDefinition(
            EmailSettings,
            "Routing addresses and optional CC lists for Admin, Apptrain and Trades. The global email signature is stored in SAR_Assets / SAR_Settings.",
            new[]
            {
                Col("SendTo", ColumnType.Text, indexed: true),
                Col("EmailAddress", ColumnType.Text),
                Col("EmailCc", ColumnType.Note)
            },
            SeedEmailSettings()),

        new ListDefinition(
            EmailTemplates,
            "Email subject templates with HTML body placeholders and an optional CC list.",
            new[]
            {
                Col("EmailSubject", ColumnType.Text, indexed: true),
                Col("EmailBody", ColumnType.Note),
                Col("EmailHelp", ColumnType.Note),
                Col("EmailCc", ColumnType.Note)
            },
            SeedEmailTemplates()),

        new ListDefinition(
            Updates,
            "Singleton (first item) holding the import database dates. VersionNumber is a legacy column that Electrotechnology Hub no longer writes or shows.",
            new[]
            {
                Col("DatabaseUpdateDate", ColumnType.DateTime),
                Col("StudentDatabaseDate", ColumnType.DateTime),
                Col("VersionNumber", ColumnType.Text)
            },
            new[]
            {
                Item(("Title", "Updates"))
            }),

        new ListDefinition(
            StudentEmploymentStatus,
            "Employment status flags against a student.",
            new[]
            {
                Col("StudentID", ColumnType.Text, indexed: true),
                Col("EmploymentStatus", ColumnType.Text),
                Col("DateofUnemployment", ColumnType.DateTime)
            }),

        new ListDefinition(
            Uee30820Units,
            "UEE30820 unit catalogue (titles and built-in improvement text). Other qualifications keep their units on SAR_Qualifications.",
            new[]
            {
                Col("Unit_Code", ColumnType.Text, indexed: true),
                Col("Unit_Title", ColumnType.Text),
                Col("ExceptionReport", ColumnType.Note)
            },
            SeedUnitCatalogue()),

        new ListDefinition(
            ElectricalResit,
            "Resit dates shown on the teacher main screen.",
            new[]
            {
                Col("Student ID", ColumnType.Text, indexed: true),
                Col("Unit", ColumnType.Text),
                Col("Resit date", ColumnType.DateTime),
                Col("Blockgroup", ColumnType.Text),
                Col("AllocatedTeacher", ColumnType.Text),
                Col("status", ColumnType.Text),
                Col("AllocatedTeacherEmail", ColumnType.Text),
                Col("EnergyspaceCreated", ColumnType.Text),
                Col("EnergyspaceAssessmentBooked", ColumnType.Text),
                Col("AttemptNo", ColumnType.Number),
                Col("Student Firstname", ColumnType.Text),
                Col("Student Surname", ColumnType.Text),
                Col("Student Email", ColumnType.Text),
                Col("Unit Name", ColumnType.Text),
                // 7.0.0 (Electrotechnology Resit merge): the qualification the resit was booked under. Set when the row is
                // created and kept on later saves. Blank rows are filled with the default qualification.
                Col("QualificationCode", ColumnType.Text, indexed: true),
                // 7.0.0 (additive): the passed resit reminder a teacher or staff member cleared (key student|unit|date). Clearing
                // never deletes the row or changes the Energyspace ticks.
                Col(ResitReminders.ClearedField, ColumnType.Text)
            }),

        new ListDefinition(
            ExemplarProfilingStudentDb,
            "Override email for Exemplar API lookup (merge by StudentID).",
            new[]
            {
                Col("StudentID", ColumnType.Text, indexed: true),
                Col("ExemplarProfilingEmail", ColumnType.Text)
            }),

        // Optional Owner allow-list. Created on first set-up so later role checks have a place to live.
        // The host Electrotechnology Hub App already has roles; this list is only a simple gate for the standalone shell.
        new ListDefinition(
            Owners,
            "People allowed to use Owner mode. If this list is empty, Owner mode stays available so the first set-up can be completed.",
            new[]
            {
                Col("UserPrincipalName", ColumnType.Text, indexed: true),
                Col("DisplayName", ColumnType.Text)
            }),

        new ListDefinition(
            Settings,
            "Singleton (first item) holding LEA / profiling thresholds, the Authority to Sit folder name, and the global email signature mode. Defaults match the UEE30820 defaults. Editable on the Settings screen.",
            new[]
            {
                Col("SwpLetThreshold", ColumnType.Number),
                Col("LepThreshold", ColumnType.Number),
                Col("DvMinimumPercent", ColumnType.Number),
                Col("DvUnitCodes", ColumnType.Text),
                Col("LeaSharePointFolder", ColumnType.Text),
                Col("SignatureMode", ColumnType.Text),
                Col("ImportedSignatureName", ColumnType.Text)
            },
            new[]
            {
                Item(
                    ("Title", "Settings"),
                    ("SwpLetThreshold", 85d),
                    ("LepThreshold", 100d),
                    ("DvMinimumPercent", 50d),
                    ("DvUnitCodes", "UEEDV0005, UEEDV0008"),
                    ("LeaSharePointFolder", "LEA Authorisation Forms"))
            }),

        // test18: per-qualification units and Authority to Sit gating. Seeded with UEE30820 (same rules as test17).
        new ListDefinition(
            Qualifications,
            "Qualifications: units, completion order and Authority to Sit gating rules per qualification code. UEE30820 is seeded with its default rules. Editable on Settings, Qualifications.",
            new[]
            {
                Col(Core.Qualifications.CodeField, ColumnType.Text, indexed: true),
                Col(Core.Qualifications.TitleField, ColumnType.Text),
                Col(Core.Qualifications.UnitsField, ColumnType.Note),
                Col(Core.Qualifications.CompletionOrderField, ColumnType.Note),
                Col(Core.Qualifications.SwpLetField, ColumnType.Text),
                Col(Core.Qualifications.LepField, ColumnType.Text),
                Col(Core.Qualifications.LicensedField, ColumnType.Text),
                Col(Core.Qualifications.AddressPanelField, ColumnType.Note),
                Col(Core.Qualifications.ReducedField, ColumnType.Note),
                Col(Core.Qualifications.UseThresholdsTabDvField, ColumnType.Boolean),
                Col(Core.Qualifications.ExemplarIdField, ColumnType.Text),
                // 7.0.0 (Electrotechnology Resit merge): the resit class group line ({abbrev}-RESIT-{suffix}-{year}) for the qualification.
                Col(ResitClassGroupSuffixField, ColumnType.Text),
                Col(ResitAbbreviationRulesField, ColumnType.Note)
            },
            SeedQualifications()),

        // test18: ticks for units outside the 29 fixed UEE30820 StudentLogs columns (other qualifications).
        new ListDefinition(
            StudentUnitFlags,
            "Unit ticks for qualifications other than UEE30820 (units that are not StudentLogs columns). One row per student with a JSON map of unit code to ticked.",
            new[]
            {
                Col("Student ID", ColumnType.Text, indexed: true),
                Col(StudentUnitFlagsStore.FlagsField, ColumnType.Note)
            }),

        // 4.0.0 (Frank, 6 Dec 7:45pm): Profiling attention results, scan history and profiling exceptions. The page still creates it on first
        // use; listing it here means Set up SharePoint, the SQL schema step, Health and the setup script include it too. Existing rows are kept.
        ProfilingAttentionStore.Definition
    };

    private static IReadOnlyList<SeedItem> SeedQualifications() =>
        new[] { new SeedItem(Core.Qualifications.ToFields(Core.Qualifications.Uee30820)) };

    /// <summary>
    /// AgreementsDetails columns match the v3.2 SQL table / spec (45 workbook fields), plus
    /// <see cref="AgreementsRetention.FieldName"/>, which is not in the workbook. Older rows omit it.
    /// The sample agreements workbook uses raw export headers (AGREEMENT_ID, STUDENT_ID, …)
    /// in row 3, after a title row and a blank row. v3.2 currently looks for the friendly
    /// names ("Student ID") and would not detect that raw header row, so a later import
    /// step must accept both names (see ExcelHeaders on each column).
    ///
    /// Teacher screens today read: Student ID, names, personal email and mobile,
    /// employer name/email, Block Group Code, and Apprenticeship Client ID.
    /// The other columns are still created because the spec and the current import both
    /// require the full set. The sample's __md5Row column is not used and is not created.
    /// </summary>
    public static IReadOnlyList<ColumnDefinition> BuildAgreementsColumns() => new[]
    {
        Col("Agreement ID", ColumnType.Text, excel: "AGREEMENT_ID"),
        Col("Student ID", ColumnType.Text, indexed: true, excel: "STUDENT_ID"),
        Col("Student Given Name", ColumnType.Text, excel: "STU_GIVEN_NAME"),
        Col("Student Family Name", ColumnType.Text, excel: "STU_FAMILY_NAME"),
        Col("Epsilon Start Date", ColumnType.DateTime, excel: "EPSILON_START_DATE"),
        Col("Epsilon End Date", ColumnType.DateTime, excel: "EPSILON_END_DATE"),
        Col("Student Personal Email", ColumnType.Text, excel: "STU_PERS_EMAIL"),
        Col("Student Personal Mobile", ColumnType.Text, excel: "STU_MOBILE_PH"),
        Col("Employer Surname", ColumnType.Text, excel: "EMP_SURNAME"),
        Col("Employer Given Name", ColumnType.Text, excel: "EMP_GIVEN_NM"),
        Col("Employer Contact Phone", ColumnType.Text, excel: "EMP_CNT_PH"),
        Col("Employer Email", ColumnType.Text, excel: "EMPLOYER_EMAIL"),
        Col("Agreement Category", ColumnType.Text, excel: "AGREEMENT_CAT"),
        Col("Course", ColumnType.Text, excel: "COURSE_CD"),
        Col("Course Title", ColumnType.Text, excel: "COURSE_TITLE"),
        Col("Course Status", ColumnType.Text, excel: "COURSE_STATUS"),
        Col("Course Location", ColumnType.Text, excel: "LOCATION"),
        Col("Block Group Code", ColumnType.Text, indexed: true, excel: "BLOCK_GROUP_CD"),
        Col("Agreement Status", ColumnType.Text, excel: "AGREEMENT_STATUS"),
        Col("Agreement Task", ColumnType.Text, excel: "AGREEMENT_TASK"),
        Col("Employer Name", ColumnType.Text, excel: "EMPLOYER_NAME"),
        Col("Employer ABN", ColumnType.Text, excel: "EMPLOYERABN"),
        Col("School Name", ColumnType.Text, excel: "SCHOOL_NAME"),
        Col("School Email", ColumnType.Text, excel: "SCHOOL_EMAIL"),
        Col("Org Unit", ColumnType.Text, excel: "ORG_UNIT"),
        Col("Agreement Name", ColumnType.Text, excel: "AGREEMENT_NAME"),
        Col("Agreement Type Code", ColumnType.Text, excel: "AGREEMENT_TYP_CODE"),
        Col("Training Plan Generated", ColumnType.Text, excel: "TRAINING_PLAN_GENERATED"),
        Col("Signed Training Plan Uploaded", ColumnType.Text, excel: "SIGNED_TRAIN_PLAN_UPLD"),
        Col("Units for Employer Sign off", ColumnType.Text, excel: "UNITS_EMPLOY_SIGNOFF"),
        Col("Progress Report Generated", ColumnType.Text, excel: "PROGRESS_REPORT_GEN"),
        Col("Signed Progress Report Uploaded", ColumnType.Text, excel: "SIGNED_PROG_REP_UPLD"),
        Col("All Units Resulted?", ColumnType.Text, excel: "ALL_UNITS_RESULTED"),
        Col("All Units Verified?", ColumnType.Text, excel: "ALL_UNITS_VERIFIED"),
        Col("Number Units Completed", ColumnType.Number, excel: "NUMBER_UNITS_COMP"),
        Col("Course Hours Completed", ColumnType.Number, excel: "COURSE_HOURS_COMPLETED"),
        Col("Any Sanctions", ColumnType.Text, excel: "ANY_SANCTIONS"),
        Col("Completion Training Plan Generated", ColumnType.Text, excel: "COMPL_TRNG_PLAN_GEN"),
        Col("Signed Completion Training Plan Uploaded", ColumnType.Text, excel: "SIGN_COMPL_TRNG_PLAN_UPLD"),
        Col("Department Email", ColumnType.Text, excel: "DEP_EMAIL"),
        Col("Student VU Email", ColumnType.Text, excel: "STU_VU_EMAIL"),
        Col("Actual Start Date", ColumnType.DateTime, excel: "ACTUAL_START_DATE"),
        Col("Actual End Date", ColumnType.DateTime, excel: "ACTUAL_END_DATE"),
        Col("Age of Agreement", ColumnType.Number, excel: "AGE_OF_AGREEMENT"),
        Col("Apprenticeship Client ID", ColumnType.Text, excel: "APPRENT_CLIENT_ID"),
        // Written by the importer. Not read from the Agreements workbook, so a file without it still imports.
        Col(AgreementsRetention.FieldName, ColumnType.DateTime)
    };

    private static IReadOnlyList<ColumnDefinition> BuildStudentLogsColumns()
    {
        var columns = new List<ColumnDefinition>
        {
            Col("Student ID", ColumnType.Text, indexed: true),
            Col("Absent", ColumnType.Number),
            Col("Late Arrival", ColumnType.Number),
            Col("Early Departure", ColumnType.Number),
            Col("Yearly_Absent", ColumnType.Number),
            Col("Yearly_Late_Arrival", ColumnType.Number),
            Col("Yearly_Early_Departure", ColumnType.Number),
            Col("LastStudentReportDate", ColumnType.DateTime),
            Col("Apptrain-Studentbeenemailed", ColumnType.Text),
            Col("AppTrain-Haveyourangstudents", ColumnType.Text),
            Col("AppTrain-OtherFormofcontact", ColumnType.Text),
            Col("AppTrain-OtherText", ColumnType.Note),
            Col("StudentAddress", ColumnType.Note)
        };
        columns.AddRange(UnitCodes.Select(code => new ColumnDefinition(code, ColumnType.Boolean)));
        return columns;
    }

    private static IReadOnlyList<SeedItem> SeedTeachers() => BuiltInDefaults.TeacherSeeds();

    private static IReadOnlyList<SeedItem> SeedEmailSettings() => BuiltInDefaults.EmailSettingSeeds();

    private static IReadOnlyList<SeedItem> SeedEmailTemplates() => BuiltInDefaults.EmailTemplateSeeds();

    /// <summary>Titles match the current v3.2 Student Units checkboxes.</summary>
    public static IReadOnlyList<(string Code, string Title)> UnitCatalogue =>
        BuiltInDefaults.UnitCatalogue();

    private static IReadOnlyList<SeedItem> SeedUnitCatalogue() => BuiltInDefaults.UnitSeeds();

    private static ColumnDefinition Col(
        string displayName,
        ColumnType type,
        bool indexed = false,
        string? excel = null) =>
        new(displayName, type, Indexed: indexed,
            ExcelHeaders: excel is null ? new[] { displayName } : new[] { displayName, excel });

    private static SeedItem Item(params (string Key, object? Value)[] fields) =>
        new(fields.ToDictionary(f => f.Key, f => f.Value, StringComparer.OrdinalIgnoreCase));
}
