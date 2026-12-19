using System.Globalization;

namespace VUSR.SharePoint.Core;

/// <summary>14 Dec 2026 (Mockup A approved): the one Search student box on Student Reporting. It matches the Student ID, first name, surname or
/// email (personal or VU) of the students in the Agreements list (SAR_AgreementsDetails, the StudentOne import). Not case-sensitive, a part of a
/// word is enough, at least <see cref="MinChars"/> characters, up to <see cref="MaxShown"/> students in the pick list. Several words must all
/// match (so "sam smith" finds Sam Smith). A former student who is no longer in the list is still found by Student ID through the earlier
/// letter check, which the page runs when nothing here matches a Student ID.</summary>
public static class StudentSearch
{
    public const int MinChars = 2, MaxShown = 20;
    public const string TooShortText = "Type at least 2 characters to search by name or email.";
    public const string NoMatchText = "No student was found with that Student ID, name or email.";
    public const string KeysHint = "\u2191\u2193 to move, Enter to open, Esc to close";

    /// <summary>One row of the pick list.</summary>
    public sealed record Hit(string StudentId, string GivenName, string FamilyName, string Email, string BlockGroupCode)
    {
        public string Name => $"{GivenName} {FamilyName}".Trim();
    }

    public sealed record Result(string Query, bool TooShort, IReadOnlyList<Hit> Hits, int Total)
    {
        public static Result Short(string query) => new(query, true, [], 0);
        /// <summary>More matches than the list shows.</summary>
        public bool More => Total > Hits.Count;
        /// <summary>A student the typed text names exactly (the full Student ID): the page opens it straight away.</summary>
        public Hit? Exact { get; init; }
        /// <summary>Exactly one student: the page opens it straight away on Search or Enter.</summary>
        public bool OpensDirectly => !TooShort && (Exact is not null || Total == 1);
        public Hit? Direct => Exact ?? (Total == 1 ? Hits[0] : null);
    }

    /// <summary>The footer line under the list (the Mockup A wording).</summary>
    public static string FooterText(Result r)
    {
        var lead = r.More
            ? $"Showing {r.Hits.Count} of {r.Total}. Type more to narrow the list."
            : $"{r.Total} {(r.Total == 1 ? "match" : "matches")} for \u201c{r.Query}\u201d in Student ID, first name, surname or email";
        return lead + " \u00b7 " + KeysHint;
    }

    /// <summary>True for text shaped like a Student ID (digits, possibly with a decimal part as Excel writes it): it goes to the earlier letter check
    /// when no student in the list matches.</summary>
    public static bool LooksLikeStudentId(string? text)
    {
        var t = (text ?? "").Trim();
        return t.Length > 0 && t.All(c => char.IsDigit(c) || c == '.') && t.Any(char.IsDigit);
    }

    public static Result Search(IEnumerable<IReadOnlyDictionary<string, object?>> agreements, string? rawQuery, int max = MaxShown)
    {
        var query = (rawQuery ?? "").Trim();
        query = string.Join(" ", query.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
        if (query.Length < MinChars) return Result.Short(query);
        var tokens = query.Split(' ');
        // a Student ID typed the way Excel writes it (9000002.0) is the same ID
        var idNeedle = LooksLikeStudentId(query) ? StudentId.Normalize(query) : query;

        var rows = new List<(Hit Hit, int Rank)>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var r in agreements)
        {
            var id = StudentId.Normalize(Text(r, "Student ID"));
            if (id.Length == 0) continue;
            var given = Text(r, "Student Given Name"); var family = Text(r, "Student Family Name");
            var personal = Text(r, "Student Personal Email"); var vu = Text(r, "Student VU Email");
            var block = Text(r, "Block Group Code");
            if (!seen.Add(id + "\u001f" + block)) continue;   // the same student in the same block group twice is one row
            var fields = new[] { id, given, family, personal, vu, given + " " + family, family + " " + given };
            bool Has(string token) => fields.Any(f => f.Contains(token, StringComparison.OrdinalIgnoreCase));
            var all = tokens.Length == 1 ? Has(tokens[0]) || id.Contains(idNeedle, StringComparison.OrdinalIgnoreCase) : tokens.All(Has);
            if (!all) continue;
            // the email shown is the one that matched when only the VU email did
            var email = personal.Length > 0 ? personal : vu;
            if (vu.Length > 0 && !personal.Contains(query, StringComparison.OrdinalIgnoreCase) && vu.Contains(query, StringComparison.OrdinalIgnoreCase)) email = vu;
            var rank = string.Equals(id, idNeedle, StringComparison.OrdinalIgnoreCase) ? 0 : id.StartsWith(idNeedle, StringComparison.OrdinalIgnoreCase) ? 1 : 2;
            rows.Add((new Hit(id, given, family, email, block), rank));
        }
        var ordered = rows.OrderBy(x => x.Rank)
            .ThenBy(x => x.Hit.StudentId, NaturalSortComparer.Instance).ThenBy(x => x.Hit.BlockGroupCode, NaturalSortComparer.Instance)
            .Select(x => x.Hit).ToList();
        var exact = ordered.FirstOrDefault(h => string.Equals(h.StudentId, idNeedle, StringComparison.OrdinalIgnoreCase));
        // one student in several block groups is still one student
        var students = ordered.Select(h => h.StudentId).Distinct(StringComparer.OrdinalIgnoreCase).Count();
        return new Result(query, false, ordered.Take(max).ToList(), ordered.Count) { Exact = exact ?? (students == 1 ? ordered[0] : null) };
    }

    static string Text(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) && value is not null ? value.ToString()?.Trim() ?? "" : "";
}
