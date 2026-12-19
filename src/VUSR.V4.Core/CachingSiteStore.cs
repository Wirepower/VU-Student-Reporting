namespace VUSR.SharePoint.Core;

/// <summary>
/// In-memory cache of SharePoint / local list items. Reads are served from cache after
/// the first load; writes invalidate that list so imports and editor saves stay current.
/// </summary>
public sealed class CachingSiteStore : ISiteStore, IWrapsSiteStore
{
    private readonly ISiteStore _inner;
    private readonly object _gate = new();
    private readonly Dictionary<string, IReadOnlyList<IReadOnlyDictionary<string, object?>>> _items = new(StringComparer.OrdinalIgnoreCase);

    public ISiteStore Inner => _inner;

    public CachingSiteStore(ISiteStore inner) => _inner = inner ?? throw new ArgumentNullException(nameof(inner));

    /// <summary>3.0.0 AE: raised after this app writes to a list (null = all lists), so pages that keep their own copy reload.</summary>
    public static event Action<string?>? Written;

    public void Invalidate(string? listTitle = null)
    {

        lock (_gate)
        {
            if (string.IsNullOrWhiteSpace(listTitle))
                _items.Clear();
            else
                _items.Remove(listTitle);
        }
    }

    /// <summary>A write by this app: forget the cached rows and tell listeners.</summary>
    private void Changed(string? listTitle)
    {
        Invalidate(listTitle);
        try { Written?.Invoke(listTitle); } catch { /* a listener never stops a save */ }
    }

    public Task<IReadOnlyList<string>> GetExistingTitlesAsync(CancellationToken cancellationToken = default) =>
        _inner.GetExistingTitlesAsync(cancellationToken);

    public Task<bool> ExistsAsync(string title, CancellationToken cancellationToken = default) =>
        _inner.ExistsAsync(title, cancellationToken);

    public Task CreateListAsync(ListDefinition definition, CancellationToken cancellationToken = default)
    {
        Changed(definition.Title);
        return _inner.CreateListAsync(definition, cancellationToken);
    }

    public Task CreateLibraryAsync(LibraryDefinition definition, CancellationToken cancellationToken = default) =>
        _inner.CreateLibraryAsync(definition, cancellationToken);

    public async Task SeedItemsAsync(string listTitle, IReadOnlyList<SeedItem> items, CancellationToken cancellationToken = default)
    {
        await _inner.SeedItemsAsync(listTitle, items, cancellationToken).ConfigureAwait(false);
        Changed(listTitle);
    }

    public async Task<IReadOnlyList<IReadOnlyDictionary<string, object?>>> GetItemsAsync(string listTitle, CancellationToken cancellationToken = default)
    {
        lock (_gate)
        {
            if (_items.TryGetValue(listTitle, out var cached))
                return cached;
        }
        var fresh = await _inner.GetItemsAsync(listTitle, cancellationToken).ConfigureAwait(false);
        lock (_gate)
            _items[listTitle] = fresh;
        return fresh;
    }

    public Task<StoredList?> GetListAsync(string title, CancellationToken cancellationToken = default) =>
        _inner.GetListAsync(title, cancellationToken);

    public async Task AddItemsAsync(string listTitle, IReadOnlyList<IReadOnlyDictionary<string, object?>> items, CancellationToken cancellationToken = default)
    {
        await _inner.AddItemsAsync(listTitle, items, cancellationToken).ConfigureAwait(false);
        Changed(listTitle);
    }

    public async Task UpdateItemFieldsAsync(string listTitle, object itemId, IReadOnlyDictionary<string, object?> fields, CancellationToken cancellationToken = default)
    {
        await _inner.UpdateItemFieldsAsync(listTitle, itemId, fields, cancellationToken).ConfigureAwait(false);
        Changed(listTitle);
    }

    public async Task UpdateItemsAsync(string listTitle, IReadOnlyList<(object Id, IReadOnlyDictionary<string, object?> Fields)> updates, CancellationToken cancellationToken = default)
    {
        await _inner.UpdateItemsAsync(listTitle, updates, cancellationToken).ConfigureAwait(false);
        Changed(listTitle);
    }

    public async Task DeleteItemsAsync(string listTitle, IReadOnlyList<object> itemIds, CancellationToken cancellationToken = default)
    {
        await _inner.DeleteItemsAsync(listTitle, itemIds, cancellationToken).ConfigureAwait(false);
        Changed(listTitle);
    }

    public Task SaveLibraryFileAsync(string libraryTitle, string fileName, byte[] content, CancellationToken cancellationToken = default) =>
        _inner.SaveLibraryFileAsync(libraryTitle, fileName, content, cancellationToken);

    public Task EnsureLibraryFolderAsync(string libraryTitle, string folderName, CancellationToken cancellationToken = default) =>
        _inner.EnsureLibraryFolderAsync(libraryTitle, folderName, cancellationToken);

    public Task SaveLibraryFileInFolderAsync(string libraryTitle, string folderName, string fileName, byte[] content, CancellationToken cancellationToken = default) =>
        _inner.SaveLibraryFileInFolderAsync(libraryTitle, folderName, fileName, content, cancellationToken);

    public Task<LibraryFile?> TryReadLibraryFileAsync(string libraryTitle, string fileNameOrPrefix, CancellationToken cancellationToken = default) =>
        _inner.TryReadLibraryFileAsync(libraryTitle, fileNameOrPrefix, cancellationToken);

    public Task DeleteLibraryFileAsync(string libraryTitle, string fileName, CancellationToken cancellationToken = default) =>
        _inner.DeleteLibraryFileAsync(libraryTitle, fileName, cancellationToken);
}
