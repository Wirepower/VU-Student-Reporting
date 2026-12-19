namespace VUSR.SharePoint.Core;

/// <summary>
/// Low-level site operations. UI code must not call Graph (or the local store) directly.
/// </summary>
public interface ISiteStore
{
    Task<IReadOnlyList<string>> GetExistingTitlesAsync(CancellationToken cancellationToken = default);
    Task<bool> ExistsAsync(string title, CancellationToken cancellationToken = default);
    Task CreateListAsync(ListDefinition definition, CancellationToken cancellationToken = default);
    Task CreateLibraryAsync(LibraryDefinition definition, CancellationToken cancellationToken = default);
    Task SeedItemsAsync(string listTitle, IReadOnlyList<SeedItem> items, CancellationToken cancellationToken = default);
    Task<IReadOnlyList<IReadOnlyDictionary<string, object?>>> GetItemsAsync(string listTitle, CancellationToken cancellationToken = default);
    Task<StoredList?> GetListAsync(string title, CancellationToken cancellationToken = default);
    Task AddItemsAsync(string listTitle, IReadOnlyList<IReadOnlyDictionary<string, object?>> items, CancellationToken cancellationToken = default);
    Task UpdateItemFieldsAsync(string listTitle, object itemId, IReadOnlyDictionary<string, object?> fields, CancellationToken cancellationToken = default);
    Task UpdateItemsAsync(string listTitle, IReadOnlyList<(object Id, IReadOnlyDictionary<string, object?> Fields)> updates, CancellationToken cancellationToken = default);
    Task DeleteItemsAsync(string listTitle, IReadOnlyList<object> itemIds, CancellationToken cancellationToken = default);
    Task SaveLibraryFileAsync(string libraryTitle, string fileName, byte[] content, CancellationToken cancellationToken = default);
    Task EnsureLibraryFolderAsync(string libraryTitle, string folderName, CancellationToken cancellationToken = default);
    Task SaveLibraryFileInFolderAsync(string libraryTitle, string folderName, string fileName, byte[] content, CancellationToken cancellationToken = default);
    Task<LibraryFile?> TryReadLibraryFileAsync(string libraryTitle, string fileNameOrPrefix, CancellationToken cancellationToken = default);
    Task DeleteLibraryFileAsync(string libraryTitle, string fileName, CancellationToken cancellationToken = default);
}

/// <summary>
/// Optional. A store that can run one list sync (adds, updates and deletes) as a single transaction.
/// <see cref="ListSynchronizer"/> uses the first store in a wrapper chain that implements this, so a failure
/// rolls the whole sync back. SharePoint does not implement it: a failed add or update simply never reaches the deletes.
/// </summary>
public interface IAtomicListSync
{
    /// <summary>
    /// Runs <paramref name="work"/> inside one transaction. Writes made through this store (or a wrapper that
    /// forwards to it) join the transaction. On any exception nothing from <paramref name="work"/> is kept.
    /// </summary>
    Task ExecuteSyncTransactionAsync(Func<CancellationToken, Task> work, CancellationToken cancellationToken = default);
}

/// <summary>2.0.0: lists and reads every file in a library, folders included, so Copy SharePoint data to SQL can copy the libraries.
/// Read only. Paths use "/" between a folder and a file name.</summary>
public interface ILibraryFileSource
{
    Task<IReadOnlyList<LibraryEntry>> ListLibraryAsync(string libraryTitle, CancellationToken cancellationToken = default);
    Task<LibraryFile?> ReadLibraryPathAsync(string libraryTitle, string path, CancellationToken cancellationToken = default);
}

/// <summary>3.0.0 AQ: a store that wraps another (caching, Timetable-backed), so the shared copy of a letter can be read from the inner store.</summary>
public interface IWrapsSiteStore
{
    ISiteStore Inner { get; }
}

/// <summary>3.0.0 AE: a cheap change stamp for some lists (latest change time and row count) in one query, so a page can skip a full
/// reload when nothing changed. Null when the store can't tell.</summary>
public interface IListChangeStamp
{
    Task<string?> ChangeStampAsync(IReadOnlyList<string> listTitles, CancellationToken cancellationToken = default);
}

public static class ListChangeStamps
{
    /// <summary>The stamp from the first store in the wrapper chain that can give one (wrappers such as the read cache pass through).</summary>
    public static Task<string?> ForAsync(ISiteStore store, IReadOnlyList<string> listTitles, CancellationToken ct = default)
    {
        for (ISiteStore? s = store; s is not null; s = (s as IWrapsSiteStore)?.Inner)
            if (s is IListChangeStamp c) return c.ChangeStampAsync(listTitles, ct);
        return Task.FromResult<string?>(null);
    }
}

public static class SharedLetterCopy
{
    /// <summary>Reads "folder/file" from the Authority to Sit library (SharePoint, or its SQL Server copy). Null when it can't be read.</summary>
    public static async Task<byte[]?> ReadAsync(ISiteStore store, string folderAndFile, CancellationToken ct = default)
    {
        for (var s = store; s is not null; s = (s as IWrapsSiteStore)?.Inner)
            if (s is ILibraryFileSource src)
                return (await src.ReadLibraryPathAsync(SharePointSchema.LeaFormsLibrary, folderAndFile, ct).ConfigureAwait(false))?.Content;
        return null;
    }
}

/// <summary>One folder or file in a library. Size is 0 for a folder.</summary>
public sealed record LibraryEntry(string Path, bool IsFolder, long Size);

public sealed class LibraryFile
{
    public required string FileName { get; init; }
    public required byte[] Content { get; init; }
}


public interface ISharePointProvisioner
{
    Task<ProvisionCheckResult> CheckAsync(CancellationToken cancellationToken = default);

    /// <summary>
    /// Creates the full structure only when nothing is set up yet.
    /// If everything exists, changes nothing. If only some lists exist, refuses and changes nothing.
    /// </summary>
    Task<ProvisionActionResult> CreateAllAsync(IProgress<ProvisionProgress>? progress = null, CancellationToken cancellationToken = default);

    /// <summary>
    /// Creates only the missing lists and libraries. Never adds columns or otherwise alters an existing list.
    /// </summary>
    Task<ProvisionActionResult> CreateMissingOnlyAsync(IProgress<ProvisionProgress>? progress = null, CancellationToken cancellationToken = default);
}

public interface IAuthService
{
    bool IsSignedIn { get; }
    string? DisplayName { get; }
    string? UserPrincipalName { get; }
    string StatusLine { get; }
    Task<bool> SignInAsync(CancellationToken cancellationToken = default);
    Task SignOutAsync();
    Task<string?> GetAccessTokenAsync(CancellationToken cancellationToken = default);
}

public interface IOwnerAccess
{
    Task<OwnerAccessResult> CheckAsync(string? userPrincipalName, CancellationToken cancellationToken = default);
}

public sealed class OwnerAccessResult
{
    public required bool Allowed { get; init; }
    public string Reason { get; init; } = "";
}

public interface IAppSettingsStore
{
    AppSettings Load();
    void Save(AppSettings settings);
}

public sealed class ExemplarSecrets
{
    public string? Token { get; set; }
    public string? Username { get; set; }
    public string? Password { get; set; }
    public string? SettingsPassword { get; set; }
    public string? OwnerPassword { get; set; }
}

public interface ISecretStore
{
    ExemplarSecrets LoadExemplarSecrets();
    void SaveExemplarSecrets(ExemplarSecrets secrets);
}

public sealed class MailDraft
{
    public string To { get; init; } = "";
    public string Cc { get; init; } = "";
    public string Bcc { get; init; } = "";
    public string Subject { get; init; } = "";
    public string HtmlBody { get; init; } = "";
    public IReadOnlyList<string> AttachmentPaths { get; init; } = Array.Empty<string>();
    /// <summary>
    /// When true, Outlook should Display the item first so its default signature is kept,
    /// and the app body is prepended. Used when the global signature mode is None.
    /// </summary>
    public bool PreserveOutlookDefaultSignature { get; init; }
}

/// <summary>Opens an Outlook draft with Display(), or sends with MailItem.Send when delivery is set to Send automatically. Isolated so tests can use a fake.</summary>
public interface IMailSender
{
    void Display(MailDraft draft);
    void Send(MailDraft draft);
}

public sealed class MailUnavailableException : Exception
{
    public MailUnavailableException(string message, Exception? inner = null) : base(message, inner) { }
}
