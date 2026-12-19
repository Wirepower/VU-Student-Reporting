namespace VUSR.SharePoint.Core;

/// <summary>
/// Close reasons for the stay-open student list. Names match WinForms
/// ToolStripDropDownCloseReason so the UI can map them directly.
/// </summary>
public static class StayOpenDropPolicy
{
    public const string ItemClicked = "ItemClicked";
    public const string AppClicked = "AppClicked";
    public const string AppFocusChange = "AppFocusChange";
    public const string Keyboard = "Keyboard";
    public const string CloseCalled = "CloseCalled";

    /// <summary>
    /// True when a click or focus change inside the list or combo must not
    /// close the popup. Escape and an explicit Close still close it, as does
    /// a click that is genuinely outside.
    /// </summary>
    public static bool ShouldStayOpen(string? closeReason, bool pointerIsInsideListOrCombo)
    {
        if (string.Equals(closeReason, Keyboard, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(closeReason, CloseCalled, StringComparison.OrdinalIgnoreCase))
            return false;

        if (string.Equals(closeReason, ItemClicked, StringComparison.OrdinalIgnoreCase))
            return true;

        if (string.Equals(closeReason, AppClicked, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(closeReason, AppFocusChange, StringComparison.OrdinalIgnoreCase))
            return pointerIsInsideListOrCombo;

        return false;
    }
}
