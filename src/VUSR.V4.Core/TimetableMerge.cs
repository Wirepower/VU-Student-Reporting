namespace VUSR.SharePoint.Core;

/// <summary>7.0.0 (inside Electrotechnology Hub): a teacher's own block groups first in the Teacher Home block group list, in their order,
/// then the rest in the usual order. Own groups come from the Timetable (the groups the signed-in teacher teaches).</summary>
/// <summary>1.0.0 rebuild (Frank, 15 Nov 2026: Block group - student profiles was empty for a teacher with block groups). The Agreements
/// Monitoring import names a block group with its qualification in front ("UEE30820_261A", "22682VIC_26PVFW"), the timetable calls Cert III
/// groups by the short code ("261A"). Both sides are compared by <see cref="Key"/>: the part after the last underscore, trimmed, case ignored.</summary>
public static class BlockGroupCode
{
    public static string Key(string? code)
    {
        var c = (code ?? "").Trim();
        var i = c.LastIndexOf('_');
        return (i >= 0 && i < c.Length - 1 ? c[(i + 1)..] : c).Trim().ToUpperInvariant();
    }
    public static bool Same(string? a, string? b) => Key(a).Length > 0 && Key(a) == Key(b);
}

public static class BlockGroupOrder
{
    public static IReadOnlyList<string> OwnFirst(IEnumerable<string> all, IEnumerable<string>? own)
    {
        var list = all.ToList();
        var mine = (own ?? Array.Empty<string>()).Select(o => (o ?? "").Trim()).Where(o => o.Length > 0).ToList();
        if (mine.Count == 0) return list;
        var first = new List<string>();
        foreach (var o in mine)
            foreach (var b in list)
                if (BlockGroupCode.Same(b, o) && !first.Contains(b))
                    first.Add(b);
        return first.Concat(list.Where(b => !first.Contains(b))).ToList();
    }

    /// <summary>True when the block group is one of the teacher's own.</summary>
    public static bool IsOwn(string block, IEnumerable<string>? own) =>
        (own ?? Array.Empty<string>()).Any(o => BlockGroupCode.Same(o, block));
}
