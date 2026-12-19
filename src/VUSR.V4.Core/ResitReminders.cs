using System.Globalization;

namespace VUSR.SharePoint.Core;

/// <summary>7.0.0 (Frank Offer, 14 Nov 2026): one booked resit on the student profile and on Block group - student profiles.
/// Upcoming bookings say "Booked for resit". A booking whose date has passed says "Resit date passed ... enter result" until someone
/// clears that reminder.</summary>
public sealed record ResitReminder(object? ItemId, string StudentId, string Unit, DateTime ResitDate, string BlockGroup, bool Passed)
{
    public string DateText => ResitReminders.FormatDate(ResitDate);
    public string Label => OutcomeLabel ?? (Passed ? $"Resit date passed: {Unit} on {DateText}, enter result" : $"Booked for resit: {Unit} on {DateText}");
    /// <summary>4.0.0 #24: the result or no-show line from Resit Bookings (joined at read by student, unit and date). Shown the same day once
    /// marked or the result is in, and clearable like a passed reminder.</summary>
    public string? OutcomeLabel { get; init; }
    public bool Clearable => Passed || OutcomeLabel is not null;
    /// <summary>The reminder key: student, unit and date. The dismissal is stored with this key, so a new date or unit shows again.</summary>
    public string Key => ResitReminders.Key(StudentId, Unit, ResitDate);
}

/// <summary>7.0.0: the resit reminders read from SAR_ElectricalResit (the one resit list). Clearing a passed reminder writes only the
/// additive ResitReminderCleared field on that row. It never deletes the row and never changes the Energyspace ticks or any other
/// Resit assessments value.</summary>
public static class ResitReminders
{
    /// <summary>Additive SAR_ElectricalResit column. Holds the key (student|unit|date) of the passed reminder that was cleared.</summary>
    public const string ClearedField = "ResitReminderCleared";

    public static string FormatDate(DateTime d) => d.ToString("dddd, dd MMMM, yyyy", CultureInfo.GetCultureInfo("en-AU"));

    public static string Key(string studentId, string unit, DateTime date) =>
        $"{StudentId.Normalize(studentId)}|{unit.Trim().ToUpperInvariant()}|{date:yyyy-MM-dd}";

    /// <summary>Every booked resit for the student, oldest first. Passed reminders that were cleared are left out. A booking on today's
    /// date is still upcoming. It becomes passed the next day.</summary>
    public static IReadOnlyList<ResitReminder> For(IEnumerable<IReadOnlyDictionary<string, object?>> rows, string studentId, DateTime today)
    {
        var sid = StudentId.Normalize(studentId);
        var list = new List<ResitReminder>();
        foreach (var r in rows)
        {
            if (StudentId.Normalize(Text(r, "Student ID")) != sid) continue;
            if (!TryDate(r, "Resit date", out var when)) continue;
            var unit = Text(r, "Unit");
            var passed = when.Date < today.Date;
            var item = new ResitReminder(r.TryGetValue("ID", out var id) ? id : null, sid, unit, when.Date, Text(r, "Blockgroup"), passed);
            if (passed && string.Equals(Text(r, ClearedField), item.Key, StringComparison.OrdinalIgnoreCase)) continue;
            list.Add(item);
        }
        return list.OrderBy(x => x.ResitDate).ThenBy(x => x.Unit, StringComparer.OrdinalIgnoreCase).ToList();
    }

    /// <summary>Admin, Manager and Owner can clear any reminder. A teacher can clear reminders for students in their own block groups.</summary>
    public static bool CanClear(bool isStaff, IEnumerable<string> ownGroups, string studentBlockGroup) =>
        isStaff || (!string.IsNullOrWhiteSpace(studentBlockGroup) && ownGroups.Any(g => string.Equals(g?.Trim(), studentBlockGroup.Trim(), StringComparison.OrdinalIgnoreCase)));

    /// <summary>Clears one passed reminder. Upcoming bookings can't be cleared. Writes only <see cref="ClearedField"/> on that row.</summary>
    public static async Task<bool> ClearAsync(ISiteStore store, ResitReminder item, CancellationToken ct = default)
    {
        if (!item.Passed || item.ItemId is null) return false;
        await store.UpdateItemFieldsAsync(SharePointSchema.ElectricalResit, item.ItemId,
            new Dictionary<string, object?> { [ClearedField] = item.Key }, ct).ConfigureAwait(false);
        return true;
    }

    /// <summary>The banner text on the student profile: every booked resit on its own line (the screen shows each line with its own Clear).</summary>
    public static string Banner(IReadOnlyList<ResitReminder> items)
    {
        // Frank Offer (14 Nov 2026, 9:35pm): every item on its own line, no "+N more".
        return string.Join("\n", items.Select(x => x.Label));
    }

    static string Text(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var v) && v is not null ? (v.ToString() ?? "").Trim() : "";

    static bool TryDate(IReadOnlyDictionary<string, object?> row, string key, out DateTime date)
    {
        date = default;
        if (!row.TryGetValue(key, out var value) || value is null) return false;
        if (value is DateTime dt) { date = dt; return true; }
        if (value is DateTimeOffset dto) { date = dto.LocalDateTime; return true; }
        return AustralianDate.TryParse(value, out date);
    }
}
