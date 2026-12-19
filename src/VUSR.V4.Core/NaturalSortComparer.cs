namespace VUSR.SharePoint.Core;

/// <summary>Sorts block group codes and student ids so numbers run 2, 10, 23, 223 rather than 10, 2, 223, 23.</summary>
public sealed class NaturalSortComparer : IComparer<string?>
{
    public static readonly NaturalSortComparer Instance = new();

    public int Compare(string? x, string? y)
    {
        var a = x ?? "";
        var b = y ?? "";
        var i = 0;
        var j = 0;
        while (i < a.Length && j < b.Length)
        {
            if (char.IsDigit(a[i]) && char.IsDigit(b[j]))
            {
                var ie = i;
                while (ie < a.Length && char.IsDigit(a[ie])) ie++;
                var je = j;
                while (je < b.Length && char.IsDigit(b[je])) je++;
                var an = a.AsSpan(i, ie - i).TrimStart('0');
                var bn = b.AsSpan(j, je - j).TrimStart('0');
                if (an.Length != bn.Length) return an.Length.CompareTo(bn.Length);
                var cmp = an.CompareTo(bn, StringComparison.Ordinal);
                if (cmp != 0) return cmp;
                i = ie;
                j = je;
                continue;
            }

            var ca = char.ToUpperInvariant(a[i]);
            var cb = char.ToUpperInvariant(b[j]);
            if (ca != cb) return ca.CompareTo(cb);
            i++;
            j++;
        }

        return (a.Length - i).CompareTo(b.Length - j);
    }
}
