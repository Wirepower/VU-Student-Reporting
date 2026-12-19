namespace VUSR.SharePoint.Core;

/// <summary>1.0.0: plain-language Student Reporting SharePoint status for Teacher Home. Never treats sample data as a live connection.</summary>
public static class SharePointConnectionStatus
{
    public const string Connected = "Connected";
    public const string Retry = "Retry";
    public const string NotSignedIn = "Not signed in. Use the Electrotechnology Hub sign-in, then Retry.";
    public const string NoSiteUrl = "No SharePoint site URL is set in the connection.";
    public const string NotCheckedOk = "Signed in to SharePoint. The student lists have not been checked yet. Press Retry.";
    public const string SampleLabel = "SAMPLE DATA – NOT LIVE";

    public const string CheckingSharePoint = "Checking SharePoint…", CheckingSql = "Checking SQL Server…";
    public const string SqlNotSetUp = "The Student Reporting tables are not set up in SQL Server yet. Ask the Owner to use Settings, Data connection, Set up SQL Server, then Retry.";
    public static string Checking(bool sqlServer) => sqlServer ? CheckingSql : CheckingSharePoint;

    /// <param name="sqlServer">2.0.0: the Hub is on SQL Server. Student Reporting is read from SQL Server, so no SharePoint site URL is needed
    /// and the messages name SQL Server, never SharePoint.</param>
    public static string Describe(bool isSample, string? modeLabel, bool signedIn, string? siteUrl, ProvisionCheckResult? lastCheck, string? loadError, bool sqlServer = false)
    {
        if (isSample)
            return string.IsNullOrWhiteSpace(modeLabel) ? SampleLabel : modeLabel.Trim();
        if (!signedIn) return NotSignedIn;
        if (!sqlServer && string.IsNullOrWhiteSpace(siteUrl)) return NoSiteUrl;
        if (!string.IsNullOrWhiteSpace(loadError)) return loadError.Trim();
        if (sqlServer) return lastCheck is { Status: ProvisionStatus.NotSetUp or ProvisionStatus.Partial } ? SqlNotSetUp : Connected;
        if (lastCheck is { Status: ProvisionStatus.NotSetUp })
            return "SharePoint lists are not set up yet. Use Settings, Data connection, Set up SharePoint, then Retry.";
        if (lastCheck is { Status: ProvisionStatus.Partial })
        {
            var n = lastCheck.Missing?.Count ?? 0;
            return n == 0
                ? "Some Student Reporting lists are missing. Use Settings, Data connection, Set up SharePoint, then Retry."
                : "Some Student Reporting lists are missing (" + n + "). Use Settings, Data connection, Set up SharePoint, then Retry.";
        }
        return Connected;
    }

    public static bool IsConnected(string status) =>
        status.StartsWith(Connected, StringComparison.Ordinal);

    public static bool IsSample(string status) =>
        status.Contains("SAMPLE", StringComparison.OrdinalIgnoreCase) || status.Contains("NOT LIVE", StringComparison.OrdinalIgnoreCase);
}
