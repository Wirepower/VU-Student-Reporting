namespace VUSR.SharePoint.Core;

public static class EmploymentStatusStore
{
    public static async Task SaveAsync(
        ISiteStore store,
        string studentId,
        string? status,
        DateTime? dateOfUnemployment,
        CancellationToken cancellationToken = default)
    {
        var sid = StudentId.Normalize(studentId);
        if (string.IsNullOrWhiteSpace(sid)) return;
        var items = await store.GetItemsAsync(SharePointSchema.StudentEmploymentStatus, cancellationToken).ConfigureAwait(false);
        var row = items.FirstOrDefault(r => StudentId.Normalize(Get(r, "StudentID")) == sid);
        var fields = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["Title"] = sid,
            ["StudentID"] = sid,
            ["EmploymentStatus"] = status,
            ["DateofUnemployment"] = dateOfUnemployment.HasValue ? dateOfUnemployment.Value.Date : null
        };
        if (row is not null && row.TryGetValue("ID", out var id) && id is not null)
            await store.UpdateItemFieldsAsync(SharePointSchema.StudentEmploymentStatus, id, fields, cancellationToken).ConfigureAwait(false);
        else
            await store.AddItemsAsync(SharePointSchema.StudentEmploymentStatus, new[] { fields }, cancellationToken).ConfigureAwait(false);
    }

    public static Task ClearAsync(ISiteStore store, string studentId, CancellationToken cancellationToken = default) =>
        SaveAsync(store, studentId, null, null, cancellationToken);

    private static string Get(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) ? value?.ToString() ?? "" : "";
}
