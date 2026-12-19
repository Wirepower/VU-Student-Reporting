namespace VUSR.SharePoint.Core;

/// <summary>
/// Frank, 6 Dec 2026 11:16am: the red EXEMPLAR PROFILING ALERT! on the Student Reporting main page.
/// It shows when the Exemplar lookup succeeded and either there are 8 or more weeks of outstanding
/// profiling cards, or a ticked unit on the Student Unit Report is below 100% Experience or
/// Demonstration using the same rounded figure the report shows (ExemplarUnitProgressParser.WholePercent).
/// Unticked units are ignored. N/A (no figure) does not trigger. 0% on a ticked unit does.
/// </summary>
public static class ExemplarProfilingAlert
{
    public const int MissingWeeksThreshold = 8;

    /// <summary>The integer percent shown on the Student Unit Report for a present figure.</summary>
    public static int ShownPercent(double value) => ExemplarUnitProgressParser.WholePercent(value);

    public static bool ShouldShow(
        bool lookupSuccessful,
        int? missingWeeks,
        ProfilingSnapshot? profiling,
        IReadOnlyDictionary<string, bool>? flags)
    {
        if (!lookupSuccessful) return false;
        if (missingWeeks >= MissingWeeksThreshold) return true;
        return HasTickedUnitBelowFull(profiling, flags);
    }

    public static bool HasTickedUnitBelowFull(ProfilingSnapshot? profiling, IReadOnlyDictionary<string, bool>? flags)
    {
        if (flags is null || profiling is not { Loaded: true }) return false;
        foreach (var pair in flags)
        {
            if (!pair.Value) continue;
            if (!profiling.Units.TryGetValue(pair.Key, out var scores) || scores is null) continue;
            if (IsBelowFull(scores.Experience) || IsBelowFull(scores.Demonstration)) return true;
        }
        return false;
    }

    /// <summary>True when a shown percent is present and below 100. N/A (no value) is not below full.</summary>
    public static bool IsBelowFull(double? value) =>
        value.HasValue && ShownPercent(value.Value) < 100;
}
