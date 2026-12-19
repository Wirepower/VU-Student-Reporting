using System.Globalization;

namespace VUSR.SharePoint.Core;

/// <summary>
/// Loads and saves LEA thresholds from SAR_Settings (first item). In offline test mode
/// this is a local JSON list under the test data folder. Missing lists or fields fall back to V3.2 defaults.
/// </summary>
public static class LeaThresholdStore
{
    public const string SwpLetField = "SwpLetThreshold";
    public const string LepField = "LepThreshold";
    public const string DvMinimumField = "DvMinimumPercent";
    public const string DvUnitsField = "DvUnitCodes";

    public static async Task<LeaThresholds> LoadAsync(ISiteStore store, CancellationToken cancellationToken = default)
    {
        if (!await store.ExistsAsync(SharePointSchema.Settings, cancellationToken).ConfigureAwait(false))
            return LeaThresholds.V32Defaults;

        var items = await store.GetItemsAsync(SharePointSchema.Settings, cancellationToken).ConfigureAwait(false);
        if (items.Count == 0) return LeaThresholds.V32Defaults;
        return FromRow(items[0]);
    }

    public static async Task SaveAsync(ISiteStore store, LeaThresholds thresholds, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(thresholds);
        if (!await store.ExistsAsync(SharePointSchema.Settings, cancellationToken).ConfigureAwait(false))
        {
            var list = SharePointSchema.FindList(SharePointSchema.Settings)
                       ?? throw new InvalidOperationException("SAR_Settings is not in the schema.");
            await store.CreateListAsync(list, cancellationToken).ConfigureAwait(false);
        }

        var fields = ToFields(thresholds);
        var items = await store.GetItemsAsync(SharePointSchema.Settings, cancellationToken).ConfigureAwait(false);
        if (items.Count == 0)
        {
            await store.AddItemsAsync(SharePointSchema.Settings, new[] { fields }, cancellationToken).ConfigureAwait(false);
            return;
        }

        items[0].TryGetValue("ID", out var id);
        await store.UpdateItemFieldsAsync(SharePointSchema.Settings, id ?? 1, fields, cancellationToken).ConfigureAwait(false);
    }

    public static LeaThresholds FromRow(IReadOnlyDictionary<string, object?> row)
    {
        var swp = ReadDouble(row, SwpLetField) ?? LeaThresholds.DefaultSwpLetAverageThreshold;
        var lep = ReadDouble(row, LepField) ?? LeaThresholds.DefaultLepAverageThreshold;
        var dvMin = ReadDouble(row, DvMinimumField) ?? LeaThresholds.DefaultDvMinimumPercent;
        var codes = LeaThresholds.ParseUnitCodes(ReadText(row, DvUnitsField));
        if (codes.Count == 0) codes = LeaThresholds.DefaultDvUnitCodes;
        return new LeaThresholds
        {
            SwpLetAverageThreshold = ClampPercent(swp),
            LepAverageThreshold = ClampPercent(lep),
            DvMinimumPercent = ClampPercent(dvMin),
            DvUnitCodes = codes
        };
    }

    public static Dictionary<string, object?> ToFields(LeaThresholds thresholds) =>
        new(StringComparer.OrdinalIgnoreCase)
        {
            ["Title"] = "Settings",
            [SwpLetField] = thresholds.SwpLetAverageThreshold,
            [LepField] = thresholds.LepAverageThreshold,
            [DvMinimumField] = thresholds.DvMinimumPercent,
            [DvUnitsField] = thresholds.DvUnitCodesText
        };

    public static bool TryParsePercent(string? text, out double value)
    {
        value = 0;
        if (string.IsNullOrWhiteSpace(text)) return false;
        var t = text.Trim().TrimEnd('%');
        if (!double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out value) &&
            !double.TryParse(t, NumberStyles.Float, CultureInfo.GetCultureInfo("en-AU"), out value))
            return false;
        if (value < 0 || value > 100) return false;
        return true;
    }

    private static double ClampPercent(double value) => Math.Clamp(value, 0, 100);

    private static double? ReadDouble(IReadOnlyDictionary<string, object?> row, string key)
    {
        if (!row.TryGetValue(key, out var value) || value is null || value is "") return null;
        if (value is double d) return d;
        if (value is float f) return f;
        if (value is decimal m) return (double)m;
        if (value is int i) return i;
        if (value is long l) return l;
        return TryParsePercent(value.ToString(), out var parsed) ? parsed : null;
    }

    private static string ReadText(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) ? value?.ToString()?.Trim() ?? "" : "";
}
