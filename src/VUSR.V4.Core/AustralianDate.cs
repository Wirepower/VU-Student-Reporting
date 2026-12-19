using System.Globalization;

namespace VUSR.SharePoint.Core;

/// <summary>
/// Parses the dd/MM/yyyy (en-AU) dates used in V3.2's Updates table and SQL export.
/// Invariant/US parsing would read 6/10/2026 as 10 June and reject 29/10/2026.
/// </summary>
public static class AustralianDate
{
    private static readonly CultureInfo Au = CultureInfo.GetCultureInfo("en-AU");

    private static readonly string[] Formats =
    {
        "d/M/yyyy",
        "dd/MM/yyyy",
        "d/M/yyyy h:mm:ss tt",
        "d/M/yyyy h:mm:ss.fff tt",
        "dd/MM/yyyy h:mm:ss tt",
        "d/M/yyyy HH:mm:ss",
        "dd/MM/yyyy HH:mm:ss",
        "yyyy-MM-dd",
        "yyyy-MM-ddTHH:mm:ss",
        "yyyy-MM-ddTHH:mm:ss.fff",
        "yyyy-MM-ddTHH:mm:ss.fffK",
        "yyyy-MM-ddTHH:mm:ssK",
        "o"
    };

    public static bool TryParse(object? value, out DateTime date)
    {
        date = default;
        if (value is null || value is "") return false;
        if (value is DateTime dt)
        {
            date = dt;
            return true;
        }
        if (value is DateTimeOffset dto)
        {
            date = dto.DateTime;
            return true;
        }

        var text = Convert.ToString(value, CultureInfo.InvariantCulture)?.Trim();
        if (string.IsNullOrWhiteSpace(text)) return false;

        if (DateTime.TryParseExact(text, Formats, Au, DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.AssumeLocal, out date))
            return true;
        if (DateTime.TryParse(text, Au, DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.AssumeLocal, out date))
            return true;
        return DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.RoundtripKind, out date);
    }

    public static DateTime? ParseOrNull(object? value) => TryParse(value, out var date) ? date : null;

    public static string Format(DateTime date) => date.ToString("dd/MM/yyyy", Au);
}
