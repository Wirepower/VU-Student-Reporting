namespace VUSR.SharePoint.Core;

/// <summary>
/// First unit-tick change on a Student Units form asks for the unit-tick password.
/// A correct password unlocks further ticks for that student until the form closes.
/// Programmatic loads should not call this.
/// </summary>
public sealed class UnitTickUnlock
{
    public const string PromptTitle = PasswordGate.UnitTickPromptTitle;
    public const string PromptText = PasswordGate.UnitTickPrompt;

    public bool Unlocked { get; private set; }

    public bool NeedsPrompt => !Unlocked;

    /// <summary>Records the first-prompt result. Returns whether the change may proceed.</summary>
    public bool AcceptPassword(bool verified)
    {
        if (Unlocked) return true;
        if (!verified) return false;
        Unlocked = true;
        return true;
    }
}

/// <summary>2.0.0 (Frank, 17 Nov 2026 6:50pm): a unit tick never changes before the Admin Override password is accepted. The box does not
/// tick itself (AutoCheck off). A click asks for the password first (only the first change on the form, as before), and only a correct
/// password lets the tick change. Cancel or a wrong password leaves it as it was. While the password box is open further clicks are
/// ignored, so only one box can be open and nothing changes underneath it.</summary>
public sealed class UnitTickGate
{
    readonly UnitTickUnlock _unlock;
    public UnitTickGate(UnitTickUnlock unlock) => _unlock = unlock;
    /// <summary>True while the password box is open.</summary>
    public bool Busy { get; private set; }
    public bool Unlocked => _unlock.Unlocked;

    /// <summary>May this click change the tick? <paramref name="askAndVerify"/> shows the password box and returns whether the password was
    /// correct. It is not called while another click is being handled or once the form is unlocked.</summary>
    public bool TryChange(Func<bool> askAndVerify)
    {
        if (Busy) return false;
        if (_unlock.Unlocked) return true;
        Busy = true;
        try { return _unlock.AcceptPassword(askAndVerify()); }
        finally { Busy = false; }
    }
}


/// <summary>4.0.0 (Frank, 23 Nov 3:07pm to 3:10pm): no password on unit ticks. Only the Owner, Managers and the authorised teacher (the same
/// people who see Generate Authority to Sit, <see cref="AtsAuthority.Authorised"/>) can change them. Everyone else sees them read-only with a
/// hover note. Each change asks to confirm and is logged with the signed-in person's name.</summary>
public static class UnitTickRules
{
    public const string ReadOnlyTip = "Only the Owner, Managers and authorised teachers can change unit ticks.";
    public const string ConfirmTitle = "Change unit tick";
    public static bool CanChange(AtsAuthority? a) => a is { Authorised: true };
    public static string Confirm(string unitCode, string studentId, string studentName, bool tickNow) =>
        tickNow ? $"Mark {unitCode} as completed for {studentId} {studentName}?".Replace("  ", " ").Replace(" ?", "?")
                : $"Remove the tick for {unitCode} for {studentId} {studentName}?".Replace("  ", " ").Replace(" ?", "?");
    public static string AuditLine(string who, string unitCode, string studentId, bool ticked) =>
        $"Student Units: {who} {(ticked ? "ticked" : "removed the tick for")} {unitCode} for student {studentId}";
}
