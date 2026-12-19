namespace VUSR.SharePoint.Core;

/// <summary>1.1.0 (Frank Offer, 14 Nov 2026, 11:49pm): a unit tick set by hand on the Authority to Sit applications page for a unit the
/// student has passed that is not in the Unit Report yet (for example UEEEL0039). Stored per student and unit with who and when. It stays
/// until the Unit Report shows the unit passed, then it clears itself.</summary>
public sealed record UnitTickOverride(string StudentId, string UnitCode, string By, DateTimeOffset AtUtc, string Reason = "");

/// <summary>1.1.0: one set of rules for the Student units window and the Authority to Sit pre-check, so the two always agree.</summary>
public static class UnitTickOverrides
{
    /// <summary>Added to the unit's tick box text in the Student units window.</summary>
    public const string Marker = " (overridden)";

    /// <summary>The Unit Report flags with the overrides added. Only units the Unit Report has not ticked count as overridden.</summary>
    public static Dictionary<string, bool> Apply(IReadOnlyDictionary<string, bool> flags, IEnumerable<UnitTickOverride>? overrides, out IReadOnlySet<string> applied)
    {
        var merged = new Dictionary<string, bool>(flags, StringComparer.OrdinalIgnoreCase);
        var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var o in overrides ?? [])
        {
            if (string.IsNullOrWhiteSpace(o.UnitCode)) continue;
            if (merged.TryGetValue(o.UnitCode, out var on) && on) continue;
            merged[o.UnitCode] = true;
            set.Add(o.UnitCode);
        }
        applied = set;
        return merged;
    }

    /// <summary>Overrides the Unit Report has caught up with (the unit is now ticked). These are cleared automatically.</summary>
    public static IReadOnlyList<UnitTickOverride> Expired(IReadOnlyDictionary<string, bool> flags, IEnumerable<UnitTickOverride>? overrides) =>
        (overrides ?? []).Where(o => flags.TryGetValue(o.UnitCode, out var on) && on).ToList();
}
