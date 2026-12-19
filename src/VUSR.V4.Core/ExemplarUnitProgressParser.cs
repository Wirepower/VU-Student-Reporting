using System.Globalization;
using System.Text.Json;

namespace VUSR.SharePoint.Core;

/// <summary>
/// Port of V3.2 ExemplarProfilingApi CollectExperienceAndDemonstrationPercentages,
/// CollectUnitPercentFromStatusArray, and StudentUnits TryComputeCardsPercent.
/// </summary>
public static class ExemplarUnitProgressParser
{
    public static readonly string[] PercentKeys =
    {
        "percentage", "completion_percentage", "completionPercentage",
        "progress_percentage", "progressPercentage"
    };

    public static readonly string[] UnitCodeKeys =
    {
        "unit_code", "unitCode", "unit", "unit_id", "unitId"
    };

    static readonly string[] ExperienceStatusNames = ["unit_experience_statuses", "unitExperienceStatuses"];
    static readonly string[] DemonstrationStatusNames = ["unit_demonstration_statuses", "unitDemonstrationStatuses"];

    /// <summary>EHA-54 (Frank, 3 Dec 2026): the official figures are the calculation.* status arrays, so they are read first.
    /// The official paths are calculation.experience_progression.unit_experience_statuses and
    /// calculation.demonstration_progression.unit_demonstration_statuses (V3.2), then direct unit_*_statuses on the document's
    /// own calculation object (not nested unit.calculation objects, which can hold 0% and would otherwise lock the figure in).
    /// Any other status array in the document only fills a unit that is still empty: a figure, once set, is never overwritten
    /// by a later array or card counts (no last-write-wins).</summary>
    public static void CollectExperienceAndDemonstration(
        JsonElement root,
        IDictionary<string, UnitPercentDraft> output,
        ISet<string>? requestedCodes)
    {
        try
        {
            foreach (var calc in OfficialCalculationObjects(root))
            {
                // 4.0.0 (5 Dec 2026 11:40pm, live Exemplar data for two students): the unit Experience figure Exemplar shows is
                // calculation.minimum_experience_progression.units[].percentage_progress (unit_code on each item). It can be over
                // 100 (e.g. 266.7) and Exemplar's page shows 100, so it is capped at 100. Read first: it is the real source.
                foreach (var prog in DirectNamed(calc, "minimum_experience_progression", "minimumExperienceProgression"))
                    foreach (var units in DirectArrays(prog, "units"))
                        ApplyStatusItems(units, requestedCodes, (code, pct) =>
                            ApplyExperience(GetOrAdd(output, code), Math.Min(100d, (double)pct), "calculation.minimum_experience_progression"),
                            MinimumExperiencePercentKeys);
                foreach (var prog in DirectNamed(calc, "experience_progression", "experienceProgression"))
                    CollectStatus(prog, output, requestedCodes, ExperienceStatusNames, ApplyExperience, "calculation", directArraysOnly: false);
                foreach (var prog in DirectNamed(calc, "demonstration_progression", "demonstrationProgression"))
                    CollectStatus(prog, output, requestedCodes, DemonstrationStatusNames, ApplyDemonstration, "calculation", directArraysOnly: false);
                CollectStatus(calc, output, requestedCodes, ExperienceStatusNames, ApplyExperience, "calculation", directArraysOnly: true);
                CollectStatus(calc, output, requestedCodes, DemonstrationStatusNames, ApplyDemonstration, "calculation", directArraysOnly: true);
            }
            CollectBoth(root, output, requestedCodes, "status array");
        }
        catch
        {
            // Best-effort parsing; UI still shows N/A if unavailable.
        }
        // 4.0.0: no FillMissingWithZero here. A missing Experience stays unset so the per-unit cards fallback can fill it
        // (ExemplarProfilingClient.GetUnitProgressAsync calls FillMissingWithZero after the cards).
    }

    static void ApplyExperience(UnitPercentDraft d, double pct, string source)
    {
        if (d.Experience.HasValue) return;
        d.Experience = pct; d.ExperienceSource = source;
    }

    static void ApplyDemonstration(UnitPercentDraft d, double pct, string source)
    {
        if (d.Demonstration.HasValue) return;
        d.Demonstration = pct; d.DemonstrationSource = source;
    }

    static void CollectBoth(JsonElement root, IDictionary<string, UnitPercentDraft> output, ISet<string>? requestedCodes, string source)
    {
        CollectStatus(root, output, requestedCodes, DemonstrationStatusNames, ApplyDemonstration, source, directArraysOnly: false);
        CollectStatus(root, output, requestedCodes, ExperienceStatusNames, ApplyExperience, source, directArraysOnly: false);
    }

    static void CollectStatus(
        JsonElement root,
        IDictionary<string, UnitPercentDraft> output,
        ISet<string>? requestedCodes,
        string[] names,
        Action<UnitPercentDraft, double, string> apply,
        string source,
        bool directArraysOnly)
    {
        void Apply(string code, decimal pct) => apply(GetOrAdd(output, code), (double)pct, source);
        if (directArraysOnly)
        {
            if (root.ValueKind != JsonValueKind.Object) return;
            foreach (var name in names)
            {
                if (TryGetPropertyIgnoreCase(root, name, out var arr) && arr.ValueKind == JsonValueKind.Array)
                    ApplyStatusItems(arr, requestedCodes, Apply);
            }
            return;
        }
        foreach (var name in names)
            CollectUnitPercentFromStatusArray(root, output, requestedCodes, name, Apply);
    }

    static readonly string[] MinimumExperiencePercentKeys = ["percentage_progress", "percentageProgress"];

    static IEnumerable<JsonElement> DirectArrays(JsonElement obj, string name)
    {
        if (obj.ValueKind == JsonValueKind.Object && TryGetPropertyIgnoreCase(obj, name, out var arr) && arr.ValueKind == JsonValueKind.Array)
            yield return arr;
    }

    static void ApplyStatusItems(JsonElement array, ISet<string>? requestedCodes, Action<string, decimal> applyPercent, string[]? percentKeys = null)
    {
        foreach (var item in array.EnumerateArray())
        {
            var unitCode = ExemplarUserSearch.GetString(item, UnitCodeKeys);
            if (string.IsNullOrWhiteSpace(unitCode))
                unitCode = GetStringFromNestedId(item);
            if (string.IsNullOrWhiteSpace(unitCode)) continue;
            if (!TryGetDecimalByPossibleKeys(item, percentKeys ?? PercentKeys, out var pct)) continue;
            var normalized = MatchUnitCode(unitCode, requestedCodes);
            if (normalized is not null)
                applyPercent(normalized, pct);
        }
    }

    /// <summary>The qualification document's own calculation object (root.calculation, or one wrapper such as data.calculation).
    /// Nested unit.calculation objects are not official and must not be read first.</summary>
    static IEnumerable<JsonElement> OfficialCalculationObjects(JsonElement root)
    {
        foreach (var host in OfficialCalculationHosts(root))
            foreach (var calc in DirectNamed(host, "calculation"))
                yield return calc;
    }

    static IEnumerable<JsonElement> OfficialCalculationHosts(JsonElement root)
    {
        yield return root;
        foreach (var wrap in DirectNamed(root, "data", "payload", "qualification", "result"))
            yield return wrap;
    }

    static IEnumerable<JsonElement> DirectNamed(JsonElement root, params string[] names)
    {
        if (root.ValueKind != JsonValueKind.Object) yield break;
        foreach (var prop in root.EnumerateObject())
        {
            if (!names.Any(n => string.Equals(prop.Name, n, StringComparison.OrdinalIgnoreCase))) continue;
            if (prop.Value.ValueKind == JsonValueKind.Object) yield return prop.Value;
            else if (prop.Value.ValueKind == JsonValueKind.Array)
            {
                foreach (var item in prop.Value.EnumerateArray())
                    if (item.ValueKind == JsonValueKind.Object) yield return item;
            }
        }
    }


    /// <summary>EHA-54: tolerant unit matching. Exemplar may send "ueeco0023", " UEECO0023 ", "UEECO0023 - Participate in ..." or
    /// "UEECO0023_R1"; each matches the requested code UEECO0023. Returns the requested code, or null when nothing matches.</summary>
    public static string? MatchUnitCode(string? raw, ISet<string>? requestedCodes)
    {
        if (string.IsNullOrWhiteSpace(raw)) return null;
        var norm = raw.Trim().ToUpperInvariant();
        if (requestedCodes is null)
        {
            var m = System.Text.RegularExpressions.Regex.Match(norm, "^[A-Z0-9]+");
            return m.Success ? m.Value : norm;
        }
        if (requestedCodes.Contains(norm)) return requestedCodes.First(c => string.Equals(c, norm, StringComparison.OrdinalIgnoreCase)).ToUpperInvariant();
        var compact = new string(norm.Where(char.IsLetterOrDigit).ToArray());
        foreach (var code in requestedCodes)
        {
            var c = code.Trim().ToUpperInvariant();
            if (c.Length == 0) continue;
            if (compact == c) return c;
            // The code must be the leading token: the next character (if any) is not a letter or digit.
            if (norm.StartsWith(c, StringComparison.Ordinal) && (norm.Length == c.Length || !char.IsLetterOrDigit(norm[c.Length]))) return c;
        }
        return null;
    }

    /// <summary>3.0.0 item 6: when Exemplar sends only one of Experience or Demonstration for a unit, the missing one is 0%
    /// (not N/A). A unit with neither figure stays N/A. Pass/fail is unchanged because N/A and 0% both fail every threshold.</summary>
    public static void FillMissingWithZero(IDictionary<string, UnitPercentDraft> output)
    {
        foreach (var d in output.Values)
        {
            if (d.Experience.HasValue && !d.Demonstration.HasValue) d.Demonstration = 0;
            else if (d.Demonstration.HasValue && !d.Experience.HasValue) d.Experience = 0;
        }
    }

    public static void CollectUnitPercentFromStatusArray(
        JsonElement root,
        IDictionary<string, UnitPercentDraft> output,
        ISet<string>? requestedCodes,
        string statusArrayPropertyName,
        Action<string, decimal> applyPercent,
        int depth = 0)
    {
        if (depth > 20) return;

        switch (root.ValueKind)
        {
            case JsonValueKind.Object:
                foreach (var prop in root.EnumerateObject())
                {
                    if (string.Equals(prop.Name, statusArrayPropertyName, StringComparison.OrdinalIgnoreCase)
                        && prop.Value.ValueKind == JsonValueKind.Array)
                    {
                        ApplyStatusItems(prop.Value, requestedCodes, applyPercent);
                    }
                    else
                    {
                        CollectUnitPercentFromStatusArray(prop.Value, output, requestedCodes, statusArrayPropertyName, applyPercent, depth + 1);
                    }
                }
                break;
            case JsonValueKind.Array:
                foreach (var item in root.EnumerateArray())
                    CollectUnitPercentFromStatusArray(item, output, requestedCodes, statusArrayPropertyName, applyPercent, depth + 1);
                break;
        }
    }

    public static double? TryComputeCardsPercent(string? cardsRawJson)
    {
        try
        {
            if (string.IsNullOrWhiteSpace(cardsRawJson)) return null;
            using var doc = JsonDocument.Parse(cardsRawJson);
            var root = doc.RootElement;
            var total = 0;
            var complete = 0;
            var statusesFound = 0;
            var found = false;

            if (root.ValueKind == JsonValueKind.Array)
            {
                found = true;
                AccumulateCards(root, ref total, ref complete, ref statusesFound);
            }
            else
            {
                found = TryComputeCardsPercentFromFirstArray(root, ref total, ref complete, ref statusesFound, 0);
            }

            if (!found || total == 0) return null;
            // EHA-54: cards with no status at all say nothing about completion, so they are not counted as 100% (they used to be).
            if (statusesFound == 0) return null;
            // 4.0.0 (5 Dec evening): keep the exact share (23 of 24 = 95.8) so the shown figure drops decimals like Exemplar (95, not 96).
            return (complete / (double)total) * 100d;
        }
        catch
        {
            return null;
        }
    }

    public static string? TryGetFirstCardListRawJson(JsonElement root, params string[] names)
    {
        return TryGetFirstCardListRawJson(root, names, 0);
    }

    public static string? FormatLastCard(JsonElement root)
    {
        var raw = GetStringByPath(root, "last_card_timestamp");
        if (string.IsNullOrWhiteSpace(raw)) raw = GetStringByPath(root, "card_submission.last_card_timestamp");
        if (string.IsNullOrWhiteSpace(raw)) raw = GetStringByPossibleKeys(root, "lastCard", "last_card", "lastCardFormatted");
        if (string.IsNullOrWhiteSpace(raw)) return null;
        if (DateTime.TryParse(raw, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var dt) ||
            AustralianDate.TryParse(raw, out dt))
            return dt.ToString("dd/MM/yyyy", CultureInfo.GetCultureInfo("en-AU"));
        return raw;
    }

    /// <summary>Exemplar's card counts by status, from cards/summary card_status_counts. 13 Dec 2026 fix: Exemplar lists the statuses
    /// (DRAFT, SUBMITTED, APPROVED, REJECTED) in no fixed order and leaves out a status with no cards, so the counts are read by status name,
    /// never by position. SUBMITTED is "Cards submitted (Not verified)" and APPROVED is "Cards submitted (Employer Verified)". A status missing
    /// from a list that has statuses is 0. A list with no status names gives nulls (unknown), never a guess.</summary>
    public readonly record struct CardStatusCounts(int? Draft, int? Submitted, int? Approved, int? Rejected)
    {
        public bool Any => Draft is not null || Submitted is not null || Approved is not null || Rejected is not null;
    }

    public static CardStatusCounts ReadCardStatusCounts(JsonElement root)
    {
        if (root.ValueKind != JsonValueKind.Object || !TryGetPropertyIgnoreCase(root, "card_status_counts", out var arr) || arr.ValueKind != JsonValueKind.Array)
            return default;
        int draft = 0, submitted = 0, approved = 0, rejected = 0; var named = false;
        foreach (var item in arr.EnumerateArray())
        {
            if (item.ValueKind != JsonValueKind.Object) continue;
            var status = ExemplarUserSearch.GetString(item, "status", "name", "status_name", "type");
            if (string.IsNullOrWhiteSpace(status)) continue;
            named = true;
            if (!TryGetPropertyIgnoreCase(item, "count", out var countProp) || !TryParseInteger(countProp, out var count)) continue;
            switch (status.Trim().ToUpperInvariant().Replace(' ', '_').Replace('-', '_'))
            {
                case "DRAFT": case "DRAFTS": case "NOT_SUBMITTED": draft += count; break;
                case "SUBMITTED": case "NOT_VERIFIED": case "SUBMITTED_NOT_VERIFIED": case "PENDING": case "PENDING_APPROVAL": submitted += count; break;
                case "APPROVED": case "EMPLOYER_VERIFIED": case "VERIFIED": case "SUBMITTED_EMPLOYER_VERIFIED": approved += count; break;
                case "REJECTED": case "DECLINED": rejected += count; break;
            }
        }
        return named || arr.GetArrayLength() == 0 ? new CardStatusCounts(draft, submitted, approved, rejected) : default;   // an empty list is a user with no cards
    }

    /// <summary>Kept for older callers: fills the not verified (SUBMITTED) and employer verified (APPROVED) counts by status name.</summary>
    public static void ApplyCardStatusCountsFromArray(JsonElement root, ref int? notVerified, ref int? employerVerified)
    {
        var c = ReadCardStatusCounts(root);
        if (!c.Any) return;
        notVerified = c.Submitted; employerVerified = c.Approved;
    }

    public static string GetStringByPath(JsonElement root, string path)
    {
        var current = root;
        foreach (var raw in path.Split('.'))
        {
            var name = raw;
            int? index = null;
            var bracket = raw.IndexOf('[');
            if (bracket >= 0 && raw.EndsWith("]", StringComparison.Ordinal))
            {
                name = raw[..bracket];
                if (int.TryParse(raw[(bracket + 1)..^1], out var n))
                    index = n;
            }

            if (current.ValueKind != JsonValueKind.Object || !TryGetPropertyIgnoreCase(current, name, out current))
                return "";
            if (index is int i)
            {
                if (current.ValueKind != JsonValueKind.Array || i < 0 || i >= current.GetArrayLength())
                    return "";
                current = current[i];
            }
        }

        return current.ValueKind is JsonValueKind.String or JsonValueKind.Number ? current.ToString() : "";
    }

    /// <summary>4.0.0 (5 Dec 2026 evening): Exemplar's student page drops the decimals (95.8 shows as 95), so the Hub does the same
    /// for every shown figure. The small allowance stops 94.99999 from a division showing as 94. Rules still use the exact value.</summary>
    public static int WholePercent(double value) => (int)Math.Floor(value + 1e-6);

    public static string FormatPercent(double? value) =>
        value.HasValue ? WholePercent(value.Value).ToString() + "%" : "N/A";

    private static UnitPercentDraft GetOrAdd(IDictionary<string, UnitPercentDraft> output, string code)
    {
        if (!output.TryGetValue(code, out var item) || item is null)
        {
            item = new UnitPercentDraft { UnitCode = code };
            output[code] = item;
        }
        return item;
    }

    private static string GetStringFromNestedId(JsonElement item)
    {
        if (item.ValueKind != JsonValueKind.Object) return "";
        foreach (var prop in item.EnumerateObject())
        {
            if (string.Equals(prop.Name, "id", StringComparison.OrdinalIgnoreCase) && prop.Value.ValueKind == JsonValueKind.Object)
                return ExemplarUserSearch.GetString(prop.Value, "unit_code", "unitCode", "unit");
        }
        return "";
    }

    private static bool TryGetDecimalByPossibleKeys(JsonElement element, IEnumerable<string> keys, out decimal value)
    {
        value = 0;
        if (element.ValueKind != JsonValueKind.Object) return false;
        foreach (var key in keys)
        {
            if (TryGetPropertyIgnoreCase(element, key, out var prop) && TryParseDecimal(prop, out value))
                return true;
        }
        return false;
    }

    private static bool TryParseDecimal(JsonElement value, out decimal result)
    {
        result = 0;
        if (value.ValueKind == JsonValueKind.Number)
        {
            if (value.TryGetDecimal(out result)) return true;
            if (value.TryGetDouble(out var d))
            {
                result = (decimal)d;
                return true;
            }
        }
        if (value.ValueKind == JsonValueKind.String)
            return decimal.TryParse(value.GetString(), NumberStyles.Any, CultureInfo.InvariantCulture, out result);
        return false;
    }

    private static bool TryParseInteger(JsonElement value, out int result)
    {
        result = 0;
        if (value.ValueKind == JsonValueKind.Number)
        {
            if (value.TryGetInt32(out result)) return true;
            if (value.TryGetInt64(out var l) && l is >= int.MinValue and <= int.MaxValue)
            {
                result = (int)l;
                return true;
            }
        }
        if (value.ValueKind == JsonValueKind.String)
            return int.TryParse(value.GetString(), out result);
        return false;
    }

    private static bool TryGetPropertyIgnoreCase(JsonElement element, string name, out JsonElement value)
    {
        value = default;
        if (element.ValueKind != JsonValueKind.Object) return false;
        if (element.TryGetProperty(name, out value)) return true;
        foreach (var prop in element.EnumerateObject())
        {
            if (string.Equals(prop.Name, name, StringComparison.OrdinalIgnoreCase))
            {
                value = prop.Value;
                return true;
            }
        }
        return false;
    }

    private static string GetStringByPossibleKeys(JsonElement element, params string[] keys) =>
        ExemplarUserSearch.GetString(element, keys);

    private static string? TryGetFirstCardListRawJson(JsonElement root, string[] names, int depth)
    {
        if (depth > 10) return null;
        if (root.ValueKind == JsonValueKind.Object)
        {
            foreach (var prop in root.EnumerateObject())
            {
                if (names.Any(n => string.Equals(prop.Name, n, StringComparison.OrdinalIgnoreCase)) &&
                    prop.Value.ValueKind is JsonValueKind.Array or JsonValueKind.Object)
                    return prop.Value.GetRawText();
            }
            foreach (var prop in root.EnumerateObject())
            {
                var found = TryGetFirstCardListRawJson(prop.Value, names, depth + 1);
                if (found is not null) return found;
            }
        }
        else if (root.ValueKind == JsonValueKind.Array)
        {
            foreach (var item in root.EnumerateArray())
            {
                var found = TryGetFirstCardListRawJson(item, names, depth + 1);
                if (found is not null) return found;
            }
        }
        return null;
    }

    private static bool TryComputeCardsPercentFromFirstArray(JsonElement root, ref int total, ref int complete, ref int statusesFound, int depth)
    {
        if (depth > 10) return false;
        switch (root.ValueKind)
        {
            case JsonValueKind.Array:
                AccumulateCards(root, ref total, ref complete, ref statusesFound);
                return true;
            case JsonValueKind.Object:
                foreach (var prop in root.EnumerateObject())
                {
                    if (TryComputeCardsPercentFromFirstArray(prop.Value, ref total, ref complete, ref statusesFound, depth + 1))
                        return true;
                }
                return false;
            default:
                return false;
        }
    }

    private static void AccumulateCards(JsonElement array, ref int total, ref int complete, ref int statusesFound)
    {
        foreach (var item in array.EnumerateArray())
        {
            total += 1;
            var status = ExtractCardStatus(item);
            if (!string.IsNullOrWhiteSpace(status)) statusesFound += 1;
            if (IsCardCompleteStatus(status)) complete += 1;
        }
    }

    private static string ExtractCardStatus(JsonElement card)
    {
        try
        {
            if (card.ValueKind == JsonValueKind.String) return card.GetString() ?? "";
            if (card.ValueKind != JsonValueKind.Object) return "";
            foreach (var key in new[] { "status", "card_status", "state", "completion_status", "completionStatus", "cardStatus" })
            {
                if (TryGetPropertyIgnoreCase(card, key, out var v) && v.ValueKind == JsonValueKind.String)
                    return v.GetString() ?? "";
            }
            foreach (var boolKey in new[] { "approved", "is_approved", "complete", "is_complete", "completed", "is_completed" })
            {
                if (TryGetPropertyIgnoreCase(card, boolKey, out var v) && v.ValueKind == JsonValueKind.True)
                    return boolKey;
            }
            return "";
        }
        catch
        {
            return "";
        }
    }

    private static bool IsCardCompleteStatus(string? status)
    {
        if (string.IsNullOrWhiteSpace(status)) return false;
        var s = status.Trim().ToUpperInvariant();
        return s.Contains("APPROVED") || s.Contains("COMPLETE") || s.Contains("COMPLETED") ||
               s.Contains("SUBMITTED") || s.Contains("VERIFIED") || s.Contains("SATISFIED") ||
               s.Contains("PASSED");
    }
}

public sealed class UnitPercentDraft
{
    public string UnitCode { get; set; } = "";
    public double? Experience { get; set; }
    public double? Demonstration { get; set; }
    public string? ExperienceCardsRawJson { get; set; }
    public string? DemonstrationCardsRawJson { get; set; }
    /// <summary>EHA-54: where each figure came from (calculation, status array, cards endpoint, cards count or zero-fill), for exemplar.log.</summary>
    public string? ExperienceSource { get; set; }
    public string? DemonstrationSource { get; set; }
}
