using System.Globalization;

namespace VUSR.SharePoint.Core;

/// <summary>V3.2 Student Units LEA / profiling thresholds, overridable from the Settings list.</summary>
public sealed class LeaThresholds
{
    public const double DefaultSwpLetAverageThreshold = 85.0;
    public const double DefaultLepAverageThreshold = 100.0;
    public const double DefaultDvMinimumPercent = 50.0;

    public static readonly string[] DefaultDvUnitCodes = { "UEEDV0005", "UEEDV0008" };

    public static LeaThresholds V32Defaults { get; } = new();

    public double SwpLetAverageThreshold { get; init; } = DefaultSwpLetAverageThreshold;
    public double LepAverageThreshold { get; init; } = DefaultLepAverageThreshold;
    public double DvMinimumPercent { get; init; } = DefaultDvMinimumPercent;
    public IReadOnlyList<string> DvUnitCodes { get; init; } = DefaultDvUnitCodes;

    public string BelowSwpLetText =>
        "Profiling below " + FormatPercentNumber(SwpLetAverageThreshold) + "%, Student doesn't meet requirements";

    public string BelowLepText =>
        "Profiling below " + FormatPercentNumber(LepAverageThreshold) + "%, Student doesn't meet requirements";

    public string DvUnitCodesText => string.Join(", ", DvUnitCodes);

    public bool IsDvUnit(string? code) =>
        !string.IsNullOrWhiteSpace(code) &&
        DvUnitCodes.Any(c => string.Equals(c, code, StringComparison.OrdinalIgnoreCase));

    public static string FormatPercentNumber(double value)
    {
        var rounded = Math.Round(value, 2, MidpointRounding.AwayFromZero);
        return rounded is >= 0 and <= 100 && Math.Abs(rounded - Math.Round(rounded, 0)) < 0.0000001
            ? ((int)Math.Round(rounded, 0)).ToString(CultureInfo.InvariantCulture)
            : rounded.ToString("0.##", CultureInfo.InvariantCulture);
    }

    public static IReadOnlyList<string> ParseUnitCodes(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return Array.Empty<string>();
        var list = new List<string>();
        foreach (var part in text.Split(new[] { ',', ';', ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
        {
            var code = part.Trim().ToUpperInvariant();
            if (code.Length == 0) continue;
            if (!list.Contains(code, StringComparer.OrdinalIgnoreCase))
                list.Add(code);
        }
        return list;
    }
}
