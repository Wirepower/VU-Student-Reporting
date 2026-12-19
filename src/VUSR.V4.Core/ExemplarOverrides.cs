namespace VUSR.SharePoint.Core;

public static class ExemplarOverrides
{
    public static async Task<string?> GetAsync(ISiteStore store, string studentId, CancellationToken cancellationToken = default)
    {
        var sid = StudentId.Normalize(studentId);
        var items = await store.GetItemsAsync(SharePointSchema.ExemplarProfilingStudentDb, cancellationToken).ConfigureAwait(false);
        var row = items.FirstOrDefault(r => StudentId.Normalize(Get(r, "StudentID")) == sid);
        var email = row is null ? null : Get(row, "ExemplarProfilingEmail");
        return string.IsNullOrWhiteSpace(email) ? null : email.Trim();
    }

    public static async Task SetAsync(ISiteStore store, string studentId, string? email, CancellationToken cancellationToken = default)
    {
        var sid = StudentId.Normalize(studentId);
        if (string.IsNullOrWhiteSpace(sid)) return;
        var items = await store.GetItemsAsync(SharePointSchema.ExemplarProfilingStudentDb, cancellationToken).ConfigureAwait(false);
        var row = items.FirstOrDefault(r => StudentId.Normalize(Get(r, "StudentID")) == sid);
        var value = string.IsNullOrWhiteSpace(email) ? "" : email.Trim();
        var fields = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["Title"] = sid,
            ["StudentID"] = sid,
            ["ExemplarProfilingEmail"] = value
        };
        if (row is not null && row.TryGetValue("ID", out var id) && id is not null)
            await store.UpdateItemFieldsAsync(SharePointSchema.ExemplarProfilingStudentDb, id, fields, cancellationToken).ConfigureAwait(false);
        else
            await store.AddItemsAsync(SharePointSchema.ExemplarProfilingStudentDb, new[] { fields }, cancellationToken).ConfigureAwait(false);
    }

    private static string Get(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) ? value?.ToString() ?? "" : "";
}
