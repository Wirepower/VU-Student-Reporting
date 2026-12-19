namespace VUSR.SharePoint.Core;

public enum UnitCompletionStatus
{
    /// <summary>No units ticked, or a valid prefix of the required order that is not yet complete.</summary>
    None,
    Completed,
    MissingPrerequisites
}

/// <summary>Port of v3.2 CompletionChecker, including its fixed unit order.</summary>
public static class CompletionRules
{
    /// <summary>Same order as v3.2 CompletionChecker.correctOrder / columnsToCheck (UEEEL0014 before UEEEL0012).</summary>
    public static readonly string[] CorrectOrder =
    {
        "UEECO0023", "UEECD0007", "UEECD0019", "UEECD0020", "UEECD0051",
        "UEECD0046", "UEECD0044", "UEEEL0021", "UEEEL0019", "UEERE0001",
        "UEEEL0023", "UEEEL0020", "UEEEL0025", "UEEEL0024", "UEEEL0008",
        "UEEEL0009", "UEEEL0010", "UEEDV0005", "UEEDV0008", "UEEEL0003",
        "UEEEL0018", "UEEEL0005", "UEECD0016", "UEEEL0047", "HLTAID009",
        "UETDRRF004", "UEEEL0014", "UEEEL0012", "UEEEL0039"
    };

    public const string CompletedText = "UEE30820 - Completed";
    public const string MissingPrerequisitesText = "Student Is missing pre-requisite units";

    public static UnitCompletionStatus Evaluate(IReadOnlyDictionary<string, bool> flags) => Evaluate(flags, null);

    /// <summary>test18: the qualification's completion order (UEE30820 when null, identical to test17).</summary>
    public static UnitCompletionStatus Evaluate(IReadOnlyDictionary<string, bool> flags, QualificationDefinition? qualification)
    {
        var order = qualification is null ? CorrectOrder : qualification.EffectiveCompletionOrder;
        if (order.Count == 0) return UnitCompletionStatus.None;
        var checkedUnits = new List<string>();
        var allCompleted = true;
        foreach (var code in order)
        {
            var on = flags.TryGetValue(code, out var value) && value;
            if (on) checkedUnits.Add(code);
            else allCompleted = false;
        }

        if (allCompleted) return UnitCompletionStatus.Completed;
        if (checkedUnits.Count == 0) return UnitCompletionStatus.None;
        return CheckSequentialUnits(checkedUnits, order) ? UnitCompletionStatus.None : UnitCompletionStatus.MissingPrerequisites;
    }

    public static string AlertText(UnitCompletionStatus status) => AlertText(status, null);

    /// <summary>"CODE - Completed" for the qualification ("UEE30820 - Completed" when null).</summary>
    public static string AlertText(UnitCompletionStatus status, QualificationDefinition? qualification) => status switch
    {
        UnitCompletionStatus.Completed => qualification is null ? CompletedText : qualification.CompletedText,
        UnitCompletionStatus.MissingPrerequisites => MissingPrerequisitesText,
        _ => ""
    };

    public static string AlertText(IReadOnlyDictionary<string, bool> flags) => AlertText(Evaluate(flags));

    /// <summary>Port of v3.2 CompletionChecker.CheckSequentialUnits: ticked units, in catalogue order, must be a prefix of CorrectOrder.</summary>
    public static bool CheckSequentialUnits(IReadOnlyList<string> units) => CheckSequentialUnits(units, CorrectOrder);

    public static bool CheckSequentialUnits(IReadOnlyList<string> units, IReadOnlyList<string> order)
    {
        var index = 0;
        foreach (var unit in units)
        {
            if (index >= order.Count || !string.Equals(unit, order[index], StringComparison.OrdinalIgnoreCase))
                return false;
            index++;
        }
        return true;
    }

    public static Dictionary<string, bool> FlagsFromRow(IReadOnlyDictionary<string, object?> row)
    {
        var flags = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        foreach (var code in CorrectOrder)
            flags[code] = StudentId.IsTruthyFlag(row.TryGetValue(code, out var v) ? v : null);
        return flags;
    }
}
