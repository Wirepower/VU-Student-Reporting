using System.Globalization;

namespace VUSR.SharePoint.Core;

public static class StudentId
{
    /// <summary>
    /// Shared helper used everywhere. Matches v3.2 SQLCon.NormalizeStudentIdForLogs:
    /// strips a UTF-8 BOM and truncates Excel-style values such as 9000002.0 to 9000002.
    /// </summary>
    public static string Normalize(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return "";
        var value = raw.Trim().TrimStart('\uFEFF').Trim();
        if (value.Length == 0) return "";

        if (double.TryParse(value, NumberStyles.Any, CultureInfo.InvariantCulture, out var number) ||
            double.TryParse(value, NumberStyles.Any, CultureInfo.CurrentCulture, out number))
        {
            return Math.Truncate(number).ToString("0", CultureInfo.InvariantCulture);
        }

        return value;
    }

    public static string Normalize(object? raw)
    {
        if (raw is null || raw is DBNull) return "";
        if (raw is double d) return Math.Truncate(d).ToString("0", CultureInfo.InvariantCulture);
        if (raw is float f) return Math.Truncate((double)f).ToString("0", CultureInfo.InvariantCulture);
        if (raw is decimal m) return Math.Truncate(m).ToString("0", CultureInfo.InvariantCulture);
        if (raw is int or long or short or byte) return Convert.ToInt64(raw).ToString(CultureInfo.InvariantCulture);
        return Normalize(Convert.ToString(raw, CultureInfo.InvariantCulture));
    }

    public static string StripBom(string? raw)
    {
        if (string.IsNullOrEmpty(raw)) return raw ?? "";
        return raw.TrimStart('\uFEFF');
    }

    public static bool IsTruthyFlag(object? value)
    {
        if (value is null) return false;
        if (value is bool b) return b;
        if (value is int or long or short or byte) return Convert.ToInt64(value) != 0;
        if (value is double d) return Math.Abs(d) > 0.0000001;
        var text = value.ToString()?.Trim();
        if (string.IsNullOrEmpty(text)) return false;
        if (text is "1" or "true" or "True" or "Yes" or "yes" or "Y" or "y") return true;
        return false;
    }
}
