namespace VUSR.SharePoint.Core;

/// <summary>
/// In-memory site used by unit tests (a stand-in for Graph). Also the in-process
/// model behind the local file store.
/// </summary>
public class InMemorySiteStore : ISiteStore, ILibraryFileSource, IListChangeStamp, IAtomicListSync
{
    /// <summary>3.0.0 AE: row count and a hash of every value, per list.</summary>
    public virtual Task<string?> ChangeStampAsync(IReadOnlyList<string> listTitles, CancellationToken cancellationToken = default)
    {
        lock (Gate)
        {
            var parts = new List<string>();
            foreach (var t in listTitles)
            {
                if (!Lists.TryGetValue(t, out var list)) { parts.Add(t + ":-"); continue; }
                var h = new HashCode();
                foreach (var row in list.Items)
                    foreach (var kv in row.OrderBy(k => k.Key, StringComparer.OrdinalIgnoreCase)) { h.Add(kv.Key.ToUpperInvariant()); h.Add(Convert.ToString(kv.Value, System.Globalization.CultureInfo.InvariantCulture)); }
                parts.Add(t + ":" + list.Items.Count + ":" + h.ToHashCode());
            }
            return Task.FromResult<string?>(string.Join("|", parts));
        }
    }

    protected readonly object Gate = new();
    /// <summary>Greater than zero while <see cref="ExecuteSyncTransactionAsync"/> is running. List writes skip <see cref="OnChanged"/> until it commits.</summary>
    private int _atomicDepth;
    protected readonly Dictionary<string, StoredList> Lists = new(StringComparer.OrdinalIgnoreCase);
    protected readonly Dictionary<string, Dictionary<string, byte[]>> LibraryFiles = new(StringComparer.OrdinalIgnoreCase);
    protected readonly Dictionary<string, HashSet<string>> LibraryFolders = new(StringComparer.OrdinalIgnoreCase);

    public virtual Task<IReadOnlyList<string>> GetExistingTitlesAsync(CancellationToken cancellationToken = default)
    {
        lock (Gate)
        {
            return Task.FromResult<IReadOnlyList<string>>(Lists.Keys.ToArray());
        }
    }

    public virtual Task<bool> ExistsAsync(string title, CancellationToken cancellationToken = default)
    {
        lock (Gate)
        {
            return Task.FromResult(Lists.ContainsKey(title));
        }
    }

    public virtual Task CreateListAsync(ListDefinition definition, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(definition);
        lock (Gate)
        {
            if (Lists.ContainsKey(definition.Title))
                throw new InvalidOperationException($"List '{definition.Title}' already exists and must not be altered.");

            Lists[definition.Title] = new StoredList
            {
                Title = definition.Title,
                IsLibrary = false,
                Columns = definition.Columns.Select(c => new StoredColumn
                {
                    DisplayName = c.DisplayName,
                    InternalName = c.InternalName,
                    Type = c.Type.ToString(),
                    Indexed = c.Indexed
                }).ToList(),
                Items = new List<Dictionary<string, object?>>(),
                NextId = 1
            };
        }

        NotifyChanged();
        return Task.CompletedTask;
    }

    public virtual Task CreateLibraryAsync(LibraryDefinition definition, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(definition);
        lock (Gate)
        {
            if (Lists.ContainsKey(definition.Title))
                throw new InvalidOperationException($"Library '{definition.Title}' already exists and must not be altered.");

            Lists[definition.Title] = new StoredList
            {
                Title = definition.Title,
                IsLibrary = true,
                Columns = new List<StoredColumn>(),
                Items = new List<Dictionary<string, object?>>(),
                NextId = 1
            };
        }

        NotifyChanged();
        return Task.CompletedTask;
    }

    public virtual Task SeedItemsAsync(string listTitle, IReadOnlyList<SeedItem> items, CancellationToken cancellationToken = default)
    {
        lock (Gate)
        {
            if (!Lists.TryGetValue(listTitle, out var list))
                throw new InvalidOperationException($"Cannot seed '{listTitle}' because it does not exist.");

            foreach (var item in items)
            {
                var row = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
                {
                    ["ID"] = list.NextId++
                };
                foreach (var field in item.Fields)
                    row[field.Key] = field.Value;
                list.Items.Add(row);
            }
        }

        NotifyChanged();
        return Task.CompletedTask;
    }

    public virtual Task<IReadOnlyList<IReadOnlyDictionary<string, object?>>> GetItemsAsync(
        string listTitle,
        CancellationToken cancellationToken = default)
    {
        lock (Gate)
        {
            if (!Lists.TryGetValue(listTitle, out var list))
                return Task.FromResult<IReadOnlyList<IReadOnlyDictionary<string, object?>>>(Array.Empty<IReadOnlyDictionary<string, object?>>());

            IReadOnlyList<IReadOnlyDictionary<string, object?>> copy = list.Items
                .Select(row => (IReadOnlyDictionary<string, object?>)new Dictionary<string, object?>(row, StringComparer.OrdinalIgnoreCase))
                .ToArray();
            return Task.FromResult(copy);
        }
    }

    public virtual Task<StoredList?> GetListAsync(string title, CancellationToken cancellationToken = default)
    {
        lock (Gate)
        {
            if (!Lists.TryGetValue(title, out var list))
                return Task.FromResult<StoredList?>(null);

            var copy = CloneList(list);
            return Task.FromResult<StoredList?>(copy);
        }
    }

    public virtual Task AddItemsAsync(
        string listTitle,
        IReadOnlyList<IReadOnlyDictionary<string, object?>> items,
        CancellationToken cancellationToken = default)
    {
        lock (Gate)
        {
            if (!Lists.TryGetValue(listTitle, out var list))
                throw new InvalidOperationException($"Cannot add items to '{listTitle}' because it does not exist.");

            foreach (var item in items)
            {
                var row = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
                foreach (var field in item)
                    row[field.Key] = field.Value;
                if (!row.ContainsKey("ID") || row["ID"] is null)
                    row["ID"] = list.NextId++;
                else if (row["ID"] is int id && id >= list.NextId)
                    list.NextId = id + 1;
                list.Items.Add(row);
            }
        }

        NotifyChanged();
        return Task.CompletedTask;
    }

    public virtual Task UpdateItemFieldsAsync(
        string listTitle,
        object itemId,
        IReadOnlyDictionary<string, object?> fields,
        CancellationToken cancellationToken = default)
    {
        lock (Gate)
        {
            if (!Lists.TryGetValue(listTitle, out var list))
                throw new InvalidOperationException($"Cannot update '{listTitle}' because it does not exist.");

            var row = list.Items.FirstOrDefault(r => SameId(r["ID"], itemId));
            if (row is null)
                throw new InvalidOperationException($"Item {itemId} was not found in '{listTitle}'.");

            foreach (var field in fields)
            {
                if (string.Equals(field.Key, "ID", StringComparison.OrdinalIgnoreCase)) continue;
                row[field.Key] = field.Value;
            }
        }

        NotifyChanged();
        return Task.CompletedTask;
    }

    public virtual Task UpdateItemsAsync(
        string listTitle,
        IReadOnlyList<(object Id, IReadOnlyDictionary<string, object?> Fields)> updates,
        CancellationToken cancellationToken = default)
    {
        if (updates.Count == 0) return Task.CompletedTask;
        lock (Gate)
        {
            if (!Lists.TryGetValue(listTitle, out var list))
                throw new InvalidOperationException($"Cannot update '{listTitle}' because it does not exist.");

            foreach (var update in updates)
            {
                var row = list.Items.FirstOrDefault(r => SameId(r["ID"], update.Id));
                if (row is null)
                    throw new InvalidOperationException($"Item {update.Id} was not found in '{listTitle}'.");
                foreach (var field in update.Fields)
                {
                    if (string.Equals(field.Key, "ID", StringComparison.OrdinalIgnoreCase)) continue;
                    row[field.Key] = field.Value;
                }
            }
        }

        NotifyChanged();
        return Task.CompletedTask;
    }

    public virtual Task DeleteItemsAsync(
        string listTitle,
        IReadOnlyList<object> itemIds,
        CancellationToken cancellationToken = default)
    {
        lock (Gate)
        {
            if (!Lists.TryGetValue(listTitle, out var list))
                return Task.CompletedTask;

            var remove = new HashSet<string>(itemIds.Select(IdKey), StringComparer.OrdinalIgnoreCase);
            list.Items.RemoveAll(r => remove.Contains(IdKey(r["ID"])));
        }

        NotifyChanged();
        return Task.CompletedTask;
    }

    private static bool SameId(object? left, object? right) =>
        string.Equals(IdKey(left), IdKey(right), StringComparison.OrdinalIgnoreCase);

    private static string IdKey(object? value) => value?.ToString() ?? "";


    public virtual Task EnsureLibraryFolderAsync(string libraryTitle, string folderName, CancellationToken cancellationToken = default)
    {
        var folder = LeaFolderNames.Sanitize(folderName);
        lock (Gate)
        {
            if (!Lists.TryGetValue(libraryTitle, out var list) || !list.IsLibrary)
                throw new InvalidOperationException($"Library {libraryTitle} does not exist.");
            if (!LibraryFolders.TryGetValue(libraryTitle, out var folders))
            {
                folders = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                LibraryFolders[libraryTitle] = folders;
            }
            folders.Add(folder);
        }
        NotifyChanged();
        return Task.CompletedTask;
    }

    public virtual Task SaveLibraryFileInFolderAsync(string libraryTitle, string folderName, string fileName, byte[] content, CancellationToken cancellationToken = default)
    {
        var folder = LeaFolderNames.Sanitize(folderName);
        var safe = Path.GetFileName(fileName);
        if (string.IsNullOrWhiteSpace(safe))
            throw new ArgumentException("A file name is required.", nameof(fileName));
        return SaveLibraryFileAsync(libraryTitle, folder + "/" + safe, content, cancellationToken);
    }

    public virtual Task SaveLibraryFileAsync(string libraryTitle, string fileName, byte[] content, CancellationToken cancellationToken = default)
    {
        if (string.IsNullOrWhiteSpace(fileName))
            throw new ArgumentException("A file name is required.", nameof(fileName));
        lock (Gate)
        {
            if (!Lists.TryGetValue(libraryTitle, out var list) || !list.IsLibrary)
                throw new InvalidOperationException($"Library '{libraryTitle}' does not exist.");
            if (!LibraryFiles.TryGetValue(libraryTitle, out var files))
            {
                files = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
                LibraryFiles[libraryTitle] = files;
            }
            files[fileName] = content;
        }
        NotifyChanged();
        return Task.CompletedTask;
    }

    public virtual Task<LibraryFile?> TryReadLibraryFileAsync(string libraryTitle, string fileNameOrPrefix, CancellationToken cancellationToken = default)
    {
        lock (Gate)
        {
            if (!LibraryFiles.TryGetValue(libraryTitle, out var files) || files.Count == 0)
                return Task.FromResult<LibraryFile?>(null);
            if (files.TryGetValue(fileNameOrPrefix, out var exact))
                return Task.FromResult<LibraryFile?>(new LibraryFile { FileName = fileNameOrPrefix, Content = exact });
            var match = files.FirstOrDefault(kv =>
                kv.Key.StartsWith(fileNameOrPrefix, StringComparison.OrdinalIgnoreCase));
            if (string.IsNullOrEmpty(match.Key))
                return Task.FromResult<LibraryFile?>(null);
            return Task.FromResult<LibraryFile?>(new LibraryFile { FileName = match.Key, Content = match.Value });
        }
    }

    public virtual Task DeleteLibraryFileAsync(string libraryTitle, string fileName, CancellationToken cancellationToken = default)
    {
        var safe = Path.GetFileName(fileName);
        if (string.IsNullOrWhiteSpace(safe)) return Task.CompletedTask;
        lock (Gate)
        {
            if (!LibraryFiles.TryGetValue(libraryTitle, out var files))
                return Task.CompletedTask;
            files.Remove(safe);
        }
        NotifyChanged();
        return Task.CompletedTask;
    }

    public virtual Task<IReadOnlyList<LibraryEntry>> ListLibraryAsync(string libraryTitle, CancellationToken cancellationToken = default)
    {
        lock (Gate)
        {
            var all = new List<LibraryEntry>();
            if (LibraryFolders.TryGetValue(libraryTitle, out var folders))
                all.AddRange(folders.Select(f => new LibraryEntry(f, true, 0)));
            if (LibraryFiles.TryGetValue(libraryTitle, out var files))
                all.AddRange(files.Select(kv => new LibraryEntry(kv.Key, false, kv.Value.LongLength)));
            return Task.FromResult<IReadOnlyList<LibraryEntry>>(all);
        }
    }

    public virtual Task<LibraryFile?> ReadLibraryPathAsync(string libraryTitle, string path, CancellationToken cancellationToken = default)
    {
        lock (Gate)
        {
            return Task.FromResult(LibraryFiles.TryGetValue(libraryTitle, out var files) && files.TryGetValue(path, out var bytes)
                ? new LibraryFile { FileName = path, Content = bytes }
                : null);
        }
    }

    /// <summary>Test helper: pretends a list already exists, optionally with a marker item or extra column.</summary>
    public void SeedExistingList(string title, bool isLibrary = false, IEnumerable<StoredColumn>? extraColumns = null, IEnumerable<Dictionary<string, object?>>? items = null)
    {
        lock (Gate)
        {
            var list = new StoredList
            {
                Title = title,
                IsLibrary = isLibrary,
                NextId = 1
            };
            if (extraColumns is not null)
                list.Columns.AddRange(extraColumns);
            if (items is not null)
            {
                foreach (var item in items)
                {
                    if (!item.ContainsKey("ID"))
                        item["ID"] = list.NextId++;
                    list.Items.Add(item);
                    if (item["ID"] is int id && id >= list.NextId)
                        list.NextId = id + 1;
                }
            }

            Lists[title] = list;
        }

        NotifyChanged();
    }

    /// <summary>
    /// One list sync as a single transaction. The lists are snapshotted first. Writes during
    /// <paramref name="work"/> stay in memory, and the local file store does not rewrite its JSON until the sync
    /// commits. Any exception restores the snapshot, so a failed import leaves the roster and staging lists as they were.
    /// </summary>
    public async Task ExecuteSyncTransactionAsync(Func<CancellationToken, Task> work, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(work);
        cancellationToken.ThrowIfCancellationRequested();

        Dictionary<string, StoredList> snapshot;
        lock (Gate)
            snapshot = Lists.ToDictionary(pair => pair.Key, pair => CloneList(pair.Value), StringComparer.OrdinalIgnoreCase);

        Interlocked.Increment(ref _atomicDepth);
        try
        {
            await work(cancellationToken).ConfigureAwait(false);
        }
        catch
        {
            Interlocked.Decrement(ref _atomicDepth);
            lock (Gate)
            {
                Lists.Clear();
                foreach (var pair in snapshot)
                    Lists[pair.Key] = pair.Value;
            }
            throw;
        }

        if (Interlocked.Decrement(ref _atomicDepth) == 0)
            OnChanged();
    }

    /// <summary>Persists a list change, except in the middle of <see cref="ExecuteSyncTransactionAsync"/>.</summary>
    private void NotifyChanged()
    {
        if (Volatile.Read(ref _atomicDepth) > 0) return;
        OnChanged();
    }

    protected virtual void OnChanged() { }

    protected static StoredList CloneList(StoredList list) => new()
    {
        Title = list.Title,
        IsLibrary = list.IsLibrary,
        NextId = list.NextId,
        Columns = list.Columns.Select(c => new StoredColumn
        {
            DisplayName = c.DisplayName,
            InternalName = c.InternalName,
            Type = c.Type,
            Indexed = c.Indexed
        }).ToList(),
        Items = list.Items.Select(row => new Dictionary<string, object?>(row, StringComparer.OrdinalIgnoreCase)).ToList()
    };
}
