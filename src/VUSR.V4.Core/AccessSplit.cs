namespace VUSR.SharePoint.Core;

/// <summary>
/// Which password opens which screen. The Settings password opens the Settings
/// tabs, including Check / Set up SharePoint and the monthly imports (Agreements
/// Monitoring and Unit Report). The Owner/Admin password opens only the Admin
/// upload screen (those two imports, nothing else). Either password may change
/// a unit tick. Changing passwords stays under Settings.
/// </summary>
public static class AccessSplit
{
    public const string CheckAndSetup = "Check / Set up SharePoint";
    public const string EmailSettings = "Email Settings";
    public const string EmailTemplates = "Email Templates";
    public const string Teachers = "Teachers";
    public const string ProfilingUnitsTab = "Profiling Units";
    public const string QualificationsTab = "Qualifications";
    public const string AuthorityEmails = "Authority Emails";
    public const string Imports = "Imports";
    public const string GeneralSettings = "General";
    public const string Branding = "Branding";
    public const string SharePointConnection = "SharePoint Connection";
    public const string ExemplarTab = "Exemplar";
    public const string PasswordsTab = "Passwords";
    public const string ThresholdsTab = "LEA/Profiling Thresholds";
    public const string Thresholds = "LEA thresholds";
    public const string Passwords = "Change Settings or Owner passwords";
    public const string ExemplarLogin = "Exemplar login";
    public const string TestMode = "Offline test mode";
    public const string LeaSharePointFolder = "LEA SharePoint folder";
    public const string ImportAgreements = "Import Agreements file";
    public const string ImportUnitReport = "Import Unit Report file";
    public const string UnitTickOverride = "Change a unit tick";

    public static readonly string[] SettingsScreenTabs =
    {
        GeneralSettings,
        Branding,
        SharePointConnection,
        CheckAndSetup,
        ExemplarTab,
        PasswordsTab,
        ThresholdsTab,
        EmailSettings,
        EmailTemplates,
        ProfilingUnitsTab,
        QualificationsTab,
        Teachers,
        AuthorityEmails,
        Imports
    };

    public static readonly string[] SettingsPasswordFeatures =
    {
        GeneralSettings,
        Branding,
        SharePointConnection,
        CheckAndSetup,
        ExemplarTab,
        PasswordsTab,
        ThresholdsTab,
        EmailSettings,
        EmailTemplates,
        ProfilingUnitsTab,
        QualificationsTab,
        Teachers,
        AuthorityEmails,
        Thresholds,
        Passwords,
        ExemplarLogin,
        TestMode,
        LeaSharePointFolder,
        Imports,
        ImportAgreements,
        ImportUnitReport,
        UnitTickOverride
    };

    public static readonly string[] AdminPasswordFeatures =
    {
        ImportAgreements,
        ImportUnitReport,
        UnitTickOverride
    };

    public static bool SettingsPasswordOpens(string feature) =>
        Contains(SettingsPasswordFeatures, feature);

    public static bool AdminPasswordOpens(string feature) =>
        Contains(AdminPasswordFeatures, feature);

    public static bool IsMonthlyImport(string feature) =>
        string.Equals(feature, ImportAgreements, StringComparison.Ordinal) ||
        string.Equals(feature, ImportUnitReport, StringComparison.Ordinal);

    public static bool OpensSettingsScreen(UlAccess access) => access == UlAccess.Settings;

    public static bool OpensAdminUploadScreen(UlAccess access) => access == UlAccess.Owner;

    private static bool Contains(string[] list, string feature) =>
        list.Any(x => string.Equals(x, feature, StringComparison.Ordinal));
}
