using System.Text.Json;
using System.Text.Json.Serialization;

namespace VUSR.SharePoint.Core;

/// <summary>
/// File-backed implementation of the same site interfaces, used in Offline test mode.
/// Each list is a JSON file under the test data folder (default %AppData%\VUSR-SharePoint\TestData).
/// </summary>
public sealed class LocalFileSiteStore : InMemorySiteStore
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        WriteIndented = true,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        Converters = { new ObjectValueConverter() }
    };

    private readonly string _directory;
    private readonly string _catalogPath;

    public LocalFileSiteStore(string? directory = null)
    {
        _directory = directory ?? AppPaths.TestDataDirectory;
        _catalogPath = Path.Combine(_directory, "_catalog.json");
        Directory.CreateDirectory(_directory);
        LoadFromDisk();
        EnsureLibraryFolders();
    }

    public string DirectoryPath => _directory;

    private void LoadFromDisk()
    {
        lock (Gate)
        {
            Lists.Clear();
            if (!File.Exists(_catalogPath)) return;

            try
            {
                var catalog = JsonSerializer.Deserialize<CatalogFile>(_catalogPath is not null
                    ? File.ReadAllText(_catalogPath)
                    : "", JsonOptions) ?? new CatalogFile();

                foreach (var entry in catalog.Lists)
                {
                    var path = Path.Combine(_directory, entry.FileName);
                    if (!File.Exists(path))
                    {
                        // A catalog entry without a file still counts as "the list exists"
                        // (created, but empty) so we do not auto-repair it.
                        Lists[entry.Title] = new StoredList
                        {
                            Title = entry.Title,
                            IsLibrary = entry.IsLibrary
                        };
                        continue;
                    }

                    var list = JsonSerializer.Deserialize<StoredList>(File.ReadAllText(path), JsonOptions);
                    if (list is not null)
                    {
                        list.Title = entry.Title;
                        list.IsLibrary = entry.IsLibrary;
                        Lists[entry.Title] = list;
                    }
                }
            }
            catch (JsonException)
            {
                Lists.Clear();
            }
        }
    }

    protected override void OnChanged()
    {
        lock (Gate)
        {
            Directory.CreateDirectory(_directory);
            var catalog = new CatalogFile();
            foreach (var list in Lists.Values.OrderBy(l => l.Title, StringComparer.OrdinalIgnoreCase))
            {
                var fileName = SafeFileName(list.Title) + ".json";
                catalog.Lists.Add(new CatalogEntry
                {
                    Title = list.Title,
                    IsLibrary = list.IsLibrary,
                    FileName = fileName
                });
                var path = Path.Combine(_directory, fileName);
                File.WriteAllText(path, JsonSerializer.Serialize(list, JsonOptions));
            }

            File.WriteAllText(_catalogPath, JsonSerializer.Serialize(catalog, JsonOptions));
            EnsureLibraryFolders();
        }
    }

    private void EnsureLibraryFolders()
    {
        foreach (var list in Lists.Values.Where(l => l.IsLibrary))
            Directory.CreateDirectory(Path.Combine(_directory, SafeFileName(list.Title)));
    }


    private string LibraryFolder(string libraryTitle) =>
        Path.Combine(_directory, SafeFileName(libraryTitle));


    public override Task EnsureLibraryFolderAsync(string libraryTitle, string folderName, CancellationToken cancellationToken = default)
    {
        var folder = Path.Combine(LibraryFolder(libraryTitle), LeaFolderNames.Sanitize(folderName));
        Directory.CreateDirectory(folder);
        return base.EnsureLibraryFolderAsync(libraryTitle, folderName, cancellationToken);
    }

    public override Task SaveLibraryFileInFolderAsync(string libraryTitle, string folderName, string fileName, byte[] content, CancellationToken cancellationToken = default)
    {
        var safeFolder = LeaFolderNames.Sanitize(folderName);
        var safe = Path.GetFileName(fileName);
        if (string.IsNullOrWhiteSpace(safe))
            throw new ArgumentException("A file name is required.", nameof(fileName));
        var destDir = Path.Combine(LibraryFolder(libraryTitle), safeFolder);
        Directory.CreateDirectory(destDir);
        File.WriteAllBytes(Path.Combine(destDir, safe), content);
        return base.SaveLibraryFileInFolderAsync(libraryTitle, safeFolder, safe, content, cancellationToken);
    }

    public override Task SaveLibraryFileAsync(string libraryTitle, string fileName, byte[] content, CancellationToken cancellationToken = default)
    {
        var folder = LibraryFolder(libraryTitle);
        Directory.CreateDirectory(folder);
        var safe = Path.GetFileName(fileName);
        if (string.IsNullOrWhiteSpace(safe))
            throw new ArgumentException("A file name is required.", nameof(fileName));
        var dest = Path.Combine(folder, safe);
        // Replace any previous signature so only one file is used.
        if (safe.StartsWith(SharePointSchema.SignatureFilePrefix, StringComparison.OrdinalIgnoreCase) ||
            safe.StartsWith(SharePointSchema.LogoFilePrefix, StringComparison.OrdinalIgnoreCase))
        {
            var prefix = safe.StartsWith(SharePointSchema.LogoFilePrefix, StringComparison.OrdinalIgnoreCase)
                ? SharePointSchema.LogoFilePrefix
                : SharePointSchema.SignatureFilePrefix;
            foreach (var existing in Directory.GetFiles(folder, prefix + ".*"))
            {
                try { File.Delete(existing); } catch { /* ignore */ }
            }
        }
        File.WriteAllBytes(dest, content);
        return base.SaveLibraryFileAsync(libraryTitle, safe, content, cancellationToken);
    }

    public override Task<LibraryFile?> TryReadLibraryFileAsync(string libraryTitle, string fileNameOrPrefix, CancellationToken cancellationToken = default)
    {
        var folder = LibraryFolder(libraryTitle);
        if (Directory.Exists(folder))
        {
            var exact = Path.Combine(folder, fileNameOrPrefix);
            if (File.Exists(exact))
            {
                var name = Path.GetFileName(exact);
                var bytes = File.ReadAllBytes(exact);
                return Task.FromResult<LibraryFile?>(new LibraryFile { FileName = name, Content = bytes });
            }
            var matches = Directory.GetFiles(folder, fileNameOrPrefix + "*");
            if (matches.Length > 0)
            {
                var chosen = matches.OrderByDescending(File.GetLastWriteTimeUtc).First();
                return Task.FromResult<LibraryFile?>(new LibraryFile
                {
                    FileName = Path.GetFileName(chosen),
                    Content = File.ReadAllBytes(chosen)
                });
            }
        }
        return base.TryReadLibraryFileAsync(libraryTitle, fileNameOrPrefix, cancellationToken);
    }

    public override Task DeleteLibraryFileAsync(string libraryTitle, string fileName, CancellationToken cancellationToken = default)
    {
        var folder = LibraryFolder(libraryTitle);
        var safe = Path.GetFileName(fileName);
        if (Directory.Exists(folder) && !string.IsNullOrWhiteSpace(safe))
        {
            var exact = Path.Combine(folder, safe);
            if (File.Exists(exact))
            {
                try { File.Delete(exact); } catch { /* ignore */ }
            }
        }
        return base.DeleteLibraryFileAsync(libraryTitle, safe, cancellationToken);
    }

    /// <summary>2.0.0: the files on disk (they outlast the in-memory list of a restart), with their folders.</summary>
    public override Task<IReadOnlyList<LibraryEntry>> ListLibraryAsync(string libraryTitle, CancellationToken cancellationToken = default)
    {
        var folder = LibraryFolder(libraryTitle);
        var all = new List<LibraryEntry>();
        if (Directory.Exists(folder))
        {
            foreach (var d in Directory.GetDirectories(folder, "*", SearchOption.AllDirectories))
                all.Add(new LibraryEntry(Path.GetRelativePath(folder, d).Replace('\\', '/'), true, 0));
            foreach (var f in Directory.GetFiles(folder, "*", SearchOption.AllDirectories))
                all.Add(new LibraryEntry(Path.GetRelativePath(folder, f).Replace('\\', '/'), false, new FileInfo(f).Length));
        }
        return Task.FromResult<IReadOnlyList<LibraryEntry>>(all);
    }

    public override Task<LibraryFile?> ReadLibraryPathAsync(string libraryTitle, string path, CancellationToken cancellationToken = default)
    {
        var root = Path.GetFullPath(LibraryFolder(libraryTitle));
        var full = Path.GetFullPath(Path.Combine(root, path.Replace('/', Path.DirectorySeparatorChar)));
        if (!full.StartsWith(root, StringComparison.OrdinalIgnoreCase) || !File.Exists(full))
            return base.ReadLibraryPathAsync(libraryTitle, path, cancellationToken);
        return Task.FromResult<LibraryFile?>(new LibraryFile { FileName = path, Content = File.ReadAllBytes(full) });
    }

    private static string SafeFileName(string title)
    {
        var invalid = Path.GetInvalidFileNameChars();
        var chars = title.Select(c => invalid.Contains(c) ? '_' : c).ToArray();
        return new string(chars);
    }

    private sealed class CatalogFile
    {
        public List<CatalogEntry> Lists { get; set; } = new();
    }

    private sealed class CatalogEntry
    {
        public string Title { get; set; } = "";
        public bool IsLibrary { get; set; }
        public string FileName { get; set; } = "";
    }
}

/// <summary>Lets seed values (strings, numbers, bools) round-trip through System.Text.Json's object? fields.</summary>
internal sealed class ObjectValueConverter : JsonConverter<object?>
{
    public override object? Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options) =>
        reader.TokenType switch
        {
            JsonTokenType.Null => null,
            JsonTokenType.String => reader.GetString(),
            JsonTokenType.True => true,
            JsonTokenType.False => false,
            JsonTokenType.Number when reader.TryGetInt64(out var l) => l,
            JsonTokenType.Number => reader.GetDouble(),
            _ => JsonDocument.ParseValue(ref reader).RootElement.Clone()
        };

    public override void Write(Utf8JsonWriter writer, object? value, JsonSerializerOptions options)
    {
        if (value is null)
        {
            writer.WriteNullValue();
            return;
        }

        JsonSerializer.Serialize(writer, value, value.GetType(), options);
    }
}
