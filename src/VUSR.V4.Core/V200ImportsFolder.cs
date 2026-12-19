namespace VUSR.SharePoint.Core;

/// <summary>2.0.0 (Frank, 17 Nov 2026 6:56pm): on SQL Server the Imports tab has no SharePoint. The drop folder is a local folder on this PC
/// (never synced), and the text and import messages do not mention the SAR_Imports library or SharePoint time.</summary>
public static class ImportsFolder
{
    /// <summary>The local drop folder used when the Hub is on SQL Server.</summary>
    public static string SqlDirectory => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ElectrotechnologyHub-Imports");

    /// <summary>The folder Check drop folder and "use the drop folder" read, or null when there is none (SharePoint, not in test mode).</summary>
    public static string? Directory(bool testMode, bool sqlServer) => testMode ? AppPaths.TestImportsDirectory : sqlServer ? SqlDirectory : null;

    public const string HeaderNote = "File names can include a date stamp. The app looks at the header row, then picks the newest file of each type.";

    public static string DropText(bool testMode, bool sqlServer) =>
        testMode ? "TEST MODE drop folder (stands in for the SAR_Imports library): " + AppPaths.TestImportsDirectory
        : sqlServer ? "The data is in SQL Server. Choose a workbook with Import Agreements file or Import Unit Report file, or drop weekly or monthly workbooks into this folder on this PC and press Check drop folder: " + SqlDirectory + ". " + HeaderNote
        : "Drop weekly or monthly workbooks into the SAR_Imports library on the SharePoint site. " + HeaderNote;
}
