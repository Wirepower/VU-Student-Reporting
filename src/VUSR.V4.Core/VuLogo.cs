namespace VUSR.SharePoint.Core;

/// <summary>Loaded VU logo: the embedded default, or a custom file stored in SAR_Assets.</summary>
public sealed class VuLogoImage
{
    public required byte[] Bytes { get; init; }
    public required bool IsDefault { get; init; }
    public required string Source { get; init; }
    public string? FileName { get; init; }
}

/// <summary>
/// Global Victoria University logo (Teacher Home, Student Units). The default is the
/// embedded VictoriaUniversity.png resource. A replacement PNG or JPEG is stored once
/// under the Settings password in SAR_Assets (or the local test-mode stand-in) and used
/// everywhere that logo appears. Layout size is unchanged — callers scale the image to
/// the existing box. The LEA letter stamp and the email-signature banner are separate assets.
/// </summary>
public static class VuLogo
{
    public const string DefaultResourceName = "VUSR.SharePoint.Core.Assets.VictoriaUniversity.png";
    public const string FilePrefix = "vu-logo";
    public const string DefaultSourceLabel = "Embedded default: " + DefaultResourceName;
    public static readonly string[] StoredFileNames = { "vu-logo.png", "vu-logo.jpg" };
    public const int MaxBytes = 10 * 1024 * 1024;

    public static string DescribeSource(bool isDefault, string? fileName, bool testMode)
    {
        if (isDefault) return DefaultSourceLabel;
        var name = string.IsNullOrWhiteSpace(fileName) ? FilePrefix : fileName.Trim();
        return (testMode ? "Local test-mode SAR_Assets / " : "SAR_Assets / ") + name;
    }

    public static byte[] DefaultBytes()
    {
        var assembly = typeof(VuLogo).Assembly;
        using var stream = assembly.GetManifestResourceStream(DefaultResourceName)
            ?? throw new InvalidOperationException("The embedded default logo '" + DefaultResourceName + "' was not found.");
        using var memory = new MemoryStream();
        stream.CopyTo(memory);
        return memory.ToArray();
    }

    public static VuLogoImage DefaultImage() => new()
    {
        Bytes = DefaultBytes(),
        IsDefault = true,
        Source = DefaultSourceLabel,
        FileName = null
    };

    public static bool IsSupportedExtension(string? pathOrName)
    {
        var ext = Path.GetExtension(pathOrName ?? "");
        return ext.Equals(".png", StringComparison.OrdinalIgnoreCase) ||
               ext.Equals(".jpg", StringComparison.OrdinalIgnoreCase) ||
               ext.Equals(".jpeg", StringComparison.OrdinalIgnoreCase);
    }

    public static string FileNameFor(string? pathOrName)
    {
        var ext = Path.GetExtension(pathOrName ?? "");
        if (ext.Equals(".png", StringComparison.OrdinalIgnoreCase)) return FilePrefix + ".png";
        if (ext.Equals(".jpg", StringComparison.OrdinalIgnoreCase) || ext.Equals(".jpeg", StringComparison.OrdinalIgnoreCase))
            return FilePrefix + ".jpg";
        throw new ArgumentException("The logo must be a PNG or JPG file.");
    }

    public static bool TryValidateImage(byte[]? bytes, string? pathOrName, out string? error)
    {
        error = null;
        if (!IsSupportedExtension(pathOrName))
        {
            error = "Choose a PNG or JPG file.";
            return false;
        }
        if (bytes is null || bytes.Length == 0)
        {
            error = "The selected file is empty.";
            return false;
        }
        if (bytes.Length > MaxBytes)
        {
            error = "The logo is larger than 10 MB.";
            return false;
        }
        if (!LooksLikeImage(bytes, pathOrName))
        {
            error = "The selected file is not a valid PNG or JPG image.";
            return false;
        }
        return true;
    }

    public static bool LooksLikeImage(byte[] bytes, string? pathOrName)
    {
        if (bytes.Length < 4) return false;
        var ext = Path.GetExtension(pathOrName ?? "").ToLowerInvariant();
        var png = bytes[0] == 0x89 && bytes[1] == 0x50 && bytes[2] == 0x4E && bytes[3] == 0x47;
        var jpg = bytes[0] == 0xFF && bytes[1] == 0xD8 && bytes[2] == 0xFF;
        if (ext is ".png") return png;
        if (ext is ".jpg" or ".jpeg") return jpg;
        return png || jpg;
    }

    public static async Task<VuLogoImage> LoadAsync(
        ISiteStore store,
        bool testMode = false,
        CancellationToken cancellationToken = default)
    {
        try
        {
            if (await store.ExistsAsync(SharePointSchema.AssetsLibrary, cancellationToken).ConfigureAwait(false))
            {
                foreach (var name in StoredFileNames)
                {
                    var file = await store.TryReadLibraryFileAsync(
                        SharePointSchema.AssetsLibrary, name, cancellationToken).ConfigureAwait(false);
                    if (file?.Content is { Length: > 0 } && LooksLikeImage(file.Content, file.FileName))
                    {
                        return new VuLogoImage
                        {
                            Bytes = file.Content,
                            IsDefault = false,
                            Source = DescribeSource(false, file.FileName, testMode),
                            FileName = file.FileName
                        };
                    }
                }
            }
        }
        catch
        {
            // Fall back to the embedded default when the library is missing or cannot be read.
        }

        return DefaultImage();
    }

    public static async Task SaveAsync(
        ISiteStore store,
        byte[] bytes,
        string pathOrName,
        CancellationToken cancellationToken = default)
    {
        if (!TryValidateImage(bytes, pathOrName, out var error))
            throw new ArgumentException(error);
        var fileName = FileNameFor(pathOrName);
        if (!await store.ExistsAsync(SharePointSchema.AssetsLibrary, cancellationToken).ConfigureAwait(false))
        {
            var lib = SharePointSchema.Libraries.FirstOrDefault(l => l.Title == SharePointSchema.AssetsLibrary);
            if (lib is not null)
                await store.CreateLibraryAsync(lib, cancellationToken).ConfigureAwait(false);
        }
        await RemoveStoredAsync(store, cancellationToken).ConfigureAwait(false);
        await store.SaveLibraryFileAsync(
            SharePointSchema.AssetsLibrary, fileName, bytes, cancellationToken).ConfigureAwait(false);
    }

    public static async Task RestoreDefaultAsync(ISiteStore store, CancellationToken cancellationToken = default)
    {
        if (!await store.ExistsAsync(SharePointSchema.AssetsLibrary, cancellationToken).ConfigureAwait(false))
            return;
        await RemoveStoredAsync(store, cancellationToken).ConfigureAwait(false);
    }

    private static async Task RemoveStoredAsync(ISiteStore store, CancellationToken cancellationToken)
    {
        foreach (var name in StoredFileNames)
        {
            try
            {
                await store.DeleteLibraryFileAsync(SharePointSchema.AssetsLibrary, name, cancellationToken).ConfigureAwait(false);
            }
            catch
            {
                // A missing file is fine.
            }
        }
    }
}
