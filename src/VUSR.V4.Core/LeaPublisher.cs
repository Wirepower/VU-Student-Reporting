namespace VUSR.SharePoint.Core;

public sealed class LeaPublishResult
{
    public required string LocalPath { get; init; }
    public bool UploadedToSharePoint { get; init; }
    public string FolderName { get; init; } = LeaFolderNames.DefaultFolder;
    public bool UsedLocalFallback { get; init; }
    public string Reason { get; init; } = "";
}

/// <summary>
/// Always keeps a local copy of the Authority to Sit PDF, then tries to upload
/// it to the SharePoint folder. Offline test mode and upload failures stay local.
/// </summary>
public static class LeaPublisher
{
    public static readonly TimeSpan UploadTimeout = TimeSpan.FromSeconds(30);

    public static async Task<LeaPublishResult> PublishAsync(
        ISiteStore store,
        bool offlineTestMode,
        string localPdfPath,
        string? folderName,
        TimeSpan? timeout = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(store);
        if (string.IsNullOrWhiteSpace(localPdfPath) || !File.Exists(localPdfPath))
            throw new FileNotFoundException("The generated Authority to Sit PDF was not found.", localPdfPath);

        var folder = LeaFolderNames.Sanitize(folderName);
        if (offlineTestMode)
        {
            return new LeaPublishResult
            {
                LocalPath = localPdfPath,
                UploadedToSharePoint = false,
                FolderName = folder,
                UsedLocalFallback = true,
                Reason = "Offline test mode saves a local copy only. The letter was not uploaded to SharePoint."
            };
        }

        try
        {
            var bytes = File.ReadAllBytes(localPdfPath);
            var fileName = Path.GetFileName(localPdfPath);
            await LeaOutputPaths.RunWithTimeoutAsync(async () =>
            {
                await LeaLibrarySetup.EnsureAsync(store, folder, cancellationToken).ConfigureAwait(false);
                await store.SaveLibraryFileInFolderAsync(
                    SharePointSchema.LeaFormsLibrary, folder, fileName, bytes, cancellationToken).ConfigureAwait(false);
                return true;
            }, timeout ?? UploadTimeout, "LEA SharePoint upload", cancellationToken).ConfigureAwait(false);

            LeaLog.Write("LEA PDF uploaded to SharePoint folder.");
            return new LeaPublishResult
            {
                LocalPath = localPdfPath,
                UploadedToSharePoint = true,
                FolderName = folder,
                UsedLocalFallback = false,
                Reason = ""
            };
        }
        catch (Exception ex)
        {
            LeaLog.Write("LEA SharePoint upload used local fallback: " + ex.GetType().Name);
            return new LeaPublishResult
            {
                LocalPath = localPdfPath,
                UploadedToSharePoint = false,
                FolderName = folder,
                UsedLocalFallback = true,
                Reason = "The letter could not be uploaded to SharePoint in time, so a local copy was kept."
            };
        }
    }

    /// <summary>3.0.0 I: the result message, with the folder fallback (both paths named) first when the letter could not go to the LEA folder.</summary>
    public static string Describe(LeaPublishResult result, LeaOutputResolution? where) =>
        where is { UsedFallback: true } && !string.IsNullOrWhiteSpace(where.Reason) ? where.Reason + Environment.NewLine + Environment.NewLine + Describe(result) : Describe(result);

    public static string Describe(LeaPublishResult result)
    {
        var message = "The Authority to Sit letter was saved to:" + Environment.NewLine + result.LocalPath;
        if (result.UploadedToSharePoint)
        {
            message += Environment.NewLine + Environment.NewLine +
                       "It was also uploaded to the SharePoint library " + SharePointSchema.LeaFormsLibrary +
                       ", folder \"" + result.FolderName + "\".";
        }
        else if (!string.IsNullOrWhiteSpace(result.Reason))
        {
            message += Environment.NewLine + Environment.NewLine + result.Reason;
        }

        return message;
    }
}
