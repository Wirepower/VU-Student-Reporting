namespace VUSR.SharePoint.Core;

/// <summary>
/// Visibility for Teacher Home action buttons that must not depend on the selected
/// email subject. Student Units stays available for every notice type and only needs
/// a student selected. Re-allocation is handled in Electrotechnology Hub, not on this page.
/// </summary>
public static class TeacherHomeActions
{
    /// <summary>The one rule for the Check Students Units button (14 Dec 2026): it shows when a student is selected, or a former student was found by
    /// Search Student ID, and the user may use it. <paramref name="canEditUnits"/> is the "Can edit student units" permission: the Owner and
    /// Managers always, anyone else when ticked in Edit user (the Hub answers through the host callback).</summary>
    public static bool ShowStudentUnits(bool studentSelected, bool canEditUnits = true, bool formerStudentFound = false) =>
        canEditUnits && (studentSelected || formerStudentFound);

    public static bool RemainsVisibleForSubject(string? subject, bool studentSelected) =>
        studentSelected;
}
