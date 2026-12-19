namespace VUSR.SharePoint.Core;

/// <summary>
/// Idempotent: creates the SAR_LeaForms library and the named folder if they are
/// missing, and leaves them alone if they already exist.
/// </summary>
public static class LeaLibrarySetup
{
    public static async Task<string> EnsureAsync(ISiteStore store, string? folderName, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(store);
        var folder = LeaFolderNames.Sanitize(folderName);
        if (!await store.ExistsAsync(SharePointSchema.LeaFormsLibrary, cancellationToken).ConfigureAwait(false))
        {
            var definition = SharePointSchema.FindLibrary(SharePointSchema.LeaFormsLibrary)
                             ?? throw new InvalidOperationException("SAR_LeaForms is not in the schema.");
            await store.CreateLibraryAsync(definition, cancellationToken).ConfigureAwait(false);
        }

        await store.EnsureLibraryFolderAsync(SharePointSchema.LeaFormsLibrary, folder, cancellationToken).ConfigureAwait(false);
        return folder;
    }
}
