namespace VUSR.SharePoint.Core;

/// <summary>
/// Loads and saves the Authority to Sit email templates from SAR_EmailTemplates
/// (Title is the stable key). Missing rows fall back to the V3.2 default. Existing
/// edited rows are never overwritten by seeding.
/// </summary>
public static class LeaEmailTemplateStore
{
    public static async Task<LeaEmailTemplate> LoadAsync(ISiteStore store, LeaEmailKind kind, CancellationToken cancellationToken = default)
    {
        var found = await TryFindAsync(store, kind, cancellationToken).ConfigureAwait(false);
        if (found is null) return LeaEmailTemplates.Default(kind);
        var subject = Text(found, "EmailSubject");
        var body = Text(found, "EmailBody");
        var cc = Text(found, "EmailCc");
        if (string.IsNullOrWhiteSpace(subject)) subject = LeaEmailTemplates.Default(kind).Subject;
        if (string.IsNullOrWhiteSpace(body)) body = LeaEmailTemplates.Default(kind).HtmlBody;
        return new LeaEmailTemplate { Kind = kind, Subject = subject, HtmlBody = body, Cc = EmailAddressList.Normalize(cc) };
    }

    public static Task SaveAsync(ISiteStore store, LeaEmailTemplate template, CancellationToken cancellationToken = default) =>
        SaveTitledAsync(store, LeaEmailTemplates.TitleOf(template.Kind), template, cancellationToken);

    /// <summary>3.0.0 L: the organisation's own default for this template, or null when none was saved.</summary>
    public static async Task<LeaEmailTemplate?> LoadSavedDefaultAsync(ISiteStore store, LeaEmailKind kind, CancellationToken cancellationToken = default)
    {
        var found = await TryFindTitleAsync(store, LeaEmailTemplates.TitleOf(kind) + LeaEmailTemplates.SavedDefaultSuffix, cancellationToken).ConfigureAwait(false);
        if (found is null || Text(found, "EmailBody").Length == 0) return null;
        return new LeaEmailTemplate { Kind = kind, Subject = Text(found, "EmailSubject"), HtmlBody = Text(found, "EmailBody"), Cc = EmailAddressList.Normalize(Text(found, "EmailCc")) };
    }

    /// <summary>3.0.0 L: Restore default. The organisation's saved default when there is one, else the built-in default.</summary>
    public static async Task<LeaEmailTemplate> RestoreDefaultAsync(ISiteStore store, LeaEmailKind kind, CancellationToken cancellationToken = default) =>
        await LoadSavedDefaultAsync(store, kind, cancellationToken).ConfigureAwait(false) ?? LeaEmailTemplates.Default(kind);

    /// <summary>3.0.0 L: Set as default. Saves this subject, body and CC as the organisation's default for the template.</summary>
    public static Task SaveDefaultAsync(ISiteStore store, LeaEmailTemplate template, CancellationToken cancellationToken = default) =>
        SaveTitledAsync(store, LeaEmailTemplates.TitleOf(template.Kind) + LeaEmailTemplates.SavedDefaultSuffix, template, cancellationToken);

    /// <summary>3.0.0 L: one-time repair after upgrading (see AuthorityTemplateRepair). Returns the lines to tell the user, empty when
    /// nothing changed or it already ran. The repair is marked done so it never runs again.</summary>
    public static async Task<IReadOnlyList<string>> RepairOnceAsync(ISiteStore store, Action<string>? log = null, CancellationToken cancellationToken = default)
    {
        if (!await store.ExistsAsync(SharePointSchema.EmailTemplates, cancellationToken).ConfigureAwait(false)) return [];
        if (await TryFindTitleAsync(store, LeaEmailTemplates.RepairDoneTitle, cancellationToken).ConfigureAwait(false) is not null) return [];
        LeaEmailTemplate? Saved(IReadOnlyDictionary<string, object?>? row, LeaEmailKind kind) =>
            row is null ? null : new LeaEmailTemplate { Kind = kind, Subject = Text(row, "EmailSubject"), HtmlBody = Text(row, "EmailBody"), Cc = EmailAddressList.Normalize(Text(row, "EmailCc")) };
        var swp = Saved(await TryFindAsync(store, LeaEmailKind.SwpLet, cancellationToken).ConfigureAwait(false), LeaEmailKind.SwpLet);
        var lep = Saved(await TryFindAsync(store, LeaEmailKind.Lep, cancellationToken).ConfigureAwait(false), LeaEmailKind.Lep);
        var outstanding = Saved(await TryFindAsync(store, LeaEmailKind.Outstanding, cancellationToken).ConfigureAwait(false), LeaEmailKind.Outstanding);
        var result = AuthorityTemplateRepair.Plan(swp, lep, outstanding);
        foreach (var (before, after) in result.Changes)
        {
            // The old values are kept in the log (no credentials in templates), then the new default is saved.
            log?.Invoke($"Authority to Sit template repair: {LeaEmailTemplates.TitleOf(before.Kind)} was subject \"{before.Subject}\", body {before.HtmlBody.Length} characters: {before.HtmlBody}");
            await SaveAsync(store, after, cancellationToken).ConfigureAwait(false);
        }
        await store.AddItemsAsync(SharePointSchema.EmailTemplates, new[]
        {
            new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
            {
                ["Title"] = LeaEmailTemplates.RepairDoneTitle, ["EmailSubject"] = "", ["EmailBody"] = "", ["EmailCc"] = ""
            }
        }, cancellationToken).ConfigureAwait(false);
        return result.Lines;
    }

    private static async Task SaveTitledAsync(ISiteStore store, string title, LeaEmailTemplate template, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(template);
        if (!await store.ExistsAsync(SharePointSchema.EmailTemplates, cancellationToken).ConfigureAwait(false))
        {
            var list = SharePointSchema.FindList(SharePointSchema.EmailTemplates)
                       ?? throw new InvalidOperationException("SAR_EmailTemplates is not in the schema.");
            await store.CreateListAsync(list, cancellationToken).ConfigureAwait(false);
        }

        var fields = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["Title"] = title,
            ["EmailSubject"] = template.Subject ?? "",
            ["EmailBody"] = template.HtmlBody ?? "",
            ["EmailCc"] = EmailAddressList.Normalize(template.Cc)
        };
        var existing = await TryFindTitleAsync(store, title, cancellationToken).ConfigureAwait(false);
        if (existing is not null && existing.TryGetValue("ID", out var id) && id is not null)
        {
            await store.UpdateItemFieldsAsync(SharePointSchema.EmailTemplates, id, fields, cancellationToken).ConfigureAwait(false);
            return;
        }

        await store.AddItemsAsync(SharePointSchema.EmailTemplates, new[] { fields }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Adds the Authority templates only when those Title keys are missing.</summary>
    public static async Task<int> EnsureSeededAsync(ISiteStore store, CancellationToken cancellationToken = default)
    {
        if (!await store.ExistsAsync(SharePointSchema.EmailTemplates, cancellationToken).ConfigureAwait(false))
            return 0;

        var added = 0;
        foreach (var kind in new[] { LeaEmailKind.SwpLet, LeaEmailKind.Lep, LeaEmailKind.Outstanding })
        {
            if (await TryFindAsync(store, kind, cancellationToken).ConfigureAwait(false) is not null)
                continue;
            var def = LeaEmailTemplates.Default(kind);
            await store.AddItemsAsync(SharePointSchema.EmailTemplates, new[]
            {
                new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
                {
                    ["Title"] = LeaEmailTemplates.TitleOf(kind),
                    ["EmailSubject"] = def.Subject,
                    ["EmailBody"] = def.HtmlBody,
                    ["EmailCc"] = ""
                }
            }, cancellationToken).ConfigureAwait(false);
            added++;
        }

        return added;
    }

    private static Task<IReadOnlyDictionary<string, object?>?> TryFindAsync(ISiteStore store, LeaEmailKind kind, CancellationToken cancellationToken) =>
        TryFindTitleAsync(store, LeaEmailTemplates.TitleOf(kind), cancellationToken);

    private static async Task<IReadOnlyDictionary<string, object?>?> TryFindTitleAsync(
        ISiteStore store, string title, CancellationToken cancellationToken)
    {
        IReadOnlyList<IReadOnlyDictionary<string, object?>> items;
        try
        {
            items = await store.GetItemsAsync(SharePointSchema.EmailTemplates, cancellationToken).ConfigureAwait(false);
        }
        catch
        {
            return null;
        }

        return items.FirstOrDefault(r => string.Equals(Text(r, "Title"), title, StringComparison.OrdinalIgnoreCase));
    }

    private static string Text(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) ? value?.ToString()?.Trim() ?? "" : "";
}
