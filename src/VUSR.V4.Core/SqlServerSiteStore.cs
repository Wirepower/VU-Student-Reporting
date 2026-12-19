using System.Data;
using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using Microsoft.Data.SqlClient;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.Core;

/// <summary>2.0.0: a library file is larger than a SharePoint library upload from the Hub allows, so it was not saved.</summary>
public sealed class SqlLibraryFileRefusedException(string message) : InvalidOperationException(message);

/// <summary>2.0.0: Student Reporting on SQL Server. The same contract as the SharePoint (Microsoft Graph) store it replaces, so the
/// Student Reporting screens work unchanged:
/// <list type="bullet">
/// <item>A list or library is a row in dbo.SrLists, created once and never altered (creating one that exists is refused).</item>
/// <item>Items are JSON rows in dbo.SrItems with the field names the SharePoint lists use. IDs are numbers given out per list and
/// read back as text, as SharePoint does. A batch of adds, updates or deletes is one database transaction.
/// A list sync (adds, then updates, then deletes) is also one transaction, so a failure leaves the list unchanged.</item>
/// <item>Library files are varbinary(max) rows in dbo.SrFiles, up to 250 MB each (a SharePoint upload from the Hub). File names follow
/// the SharePoint rules. Saving a file of the same name replaces it. Folders are rows in dbo.SrFolders.</item>
/// </list>
/// Every value goes in as a parameter. The tables come from Set up SQL Server (schema 2).</summary>
public sealed class SqlServerSiteStore : ISiteStore, ILibraryFileSource, IListChangeStamp, IAtomicListSync
{
    /// <summary>3.0.0 AE: one query for the row count and latest change of each list.</summary>
    public Task<string?> ChangeStampAsync(IReadOnlyList<string> listTitles, CancellationToken cancellationToken = default) => Guarded<string?>(async () =>
    {
        await using var c = await OpenAsync(cancellationToken);
        var ps = listTitles.Select((t, i) => ("@l" + i, (object?)t)).ToList();
        if (ps.Count == 0) return "";
        await using var cmd = Cmd(c, null, "SELECT ListTitle, COUNT(*), MAX(UpdatedUtc), SUM(CAST(ItemId AS bigint)) FROM dbo.SrItems WHERE ListTitle IN (" + string.Join(", ", ps.Select(p => p.Item1)) + ") GROUP BY ListTitle ORDER BY ListTitle", ps);
        await using var r = await cmd.ExecuteReaderAsync(cancellationToken);
        var parts = new List<string>();
        while (await r.ReadAsync(cancellationToken))
            parts.Add(r.GetString(0) + ":" + r.GetInt32(1) + ":" + (r.IsDBNull(2) ? "" : r.GetDateTimeOffset(2).UtcTicks) + ":" + (r.IsDBNull(3) ? 0 : r.GetInt64(3)));
        return string.Join("|", parts);
    });

    private readonly V4SqlSettings _settings;
    private readonly Func<string?> _password;
    private readonly Func<string> _user;

    public SqlServerSiteStore(V4SqlSettings settings, Func<string?>? password = null, Func<string>? user = null)
    {
        _settings = settings;
        _password = password ?? (() => null);
        _user = user ?? (() => Environment.UserName);
    }

    public V4SqlSettings Settings => _settings;
    public int CommandTimeoutSeconds { get; init; } = 120;
    /// <summary>Rows per INSERT, UPDATE or DELETE statement (keeps each command under SQL Server's 2,100 parameter limit).</summary>
    public const int BatchRows = 400;
    public static long MaxFileBytes => V4SqlSchema.MaxLibraryFileBytes;
    public const int MaxFileNameLength = 255, MaxPathLength = 400;
    static readonly char[] BadFileChars = ['"', '*', ':', '<', '>', '?', '/', '\\', '|'];

    string NotSetUp => $"The Student Reporting tables are not set up in {_settings.Database} yet. The Owner can create them with Set up SQL Server.";

    // ---------- plumbing ----------

    private async Task<SqlConnection> OpenAsync(CancellationToken ct)
    {
        var c = new SqlConnection(_settings.ConnectionString(_password()));
        try { await c.OpenAsync(ct).ConfigureAwait(false); }
        catch (SqlException e) { await c.DisposeAsync(); throw new SqlServerConnectionException(SqlErrors.Plain(e, _settings), e); }
        return c;
    }

    private async Task<T> Guarded<T>(Func<Task<T>> body)
    {
        try { return await body().ConfigureAwait(false); }
        catch (SqlException e) when (e.Number == 208) { throw new SqlServerNotSetUpException(NotSetUp); }
        catch (SqlException e) { throw new SqlServerConnectionException(SqlErrors.Plain(e, _settings), e); }
    }

    private Task Guarded(Func<Task> body) => Guarded(async () => { await body().ConfigureAwait(false); return true; });

    /// <summary>The open connection and transaction for <see cref="ExecuteSyncTransactionAsync"/> on this instance.
    /// Parallel sync chunks take a turn on <see cref="SyncScope.Gate"/>: one SQL connection is not safe to use from two tasks at once.</summary>
    private static readonly AsyncLocal<SyncScope?> Ambient = new();

    private sealed class SyncScope(SqlServerSiteStore owner, SqlConnection connection, SqlTransaction transaction)
    {
        public SqlServerSiteStore Owner { get; } = owner;
        public SqlConnection Connection { get; } = connection;
        public SqlTransaction Transaction { get; } = transaction;
        public SemaphoreSlim Gate { get; } = new(1, 1);
    }

    /// <summary>
    /// Runs a list sync on one connection and one transaction. Adds, updates and deletes made through this store
    /// while <paramref name="work"/> is running join it. Any exception rolls the sync back, including item ids
    /// already handed out, so the roster or staging table is left as it was.
    /// </summary>
    public Task ExecuteSyncTransactionAsync(Func<CancellationToken, Task> work, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(work);
        return Guarded(async () =>
        {
            await using var connection = await OpenAsync(cancellationToken).ConfigureAwait(false);
            await using var transaction = (SqlTransaction)await connection.BeginTransactionAsync(cancellationToken).ConfigureAwait(false);
            var scope = new SyncScope(this, connection, transaction);
            var previous = Ambient.Value;
            Ambient.Value = scope;
            try
            {
                await work(cancellationToken).ConfigureAwait(false);
                await transaction.CommitAsync(cancellationToken).ConfigureAwait(false);
            }
            catch
            {
                try { await transaction.RollbackAsync(CancellationToken.None).ConfigureAwait(false); }
                catch { /* disposing the transaction rolls it back when this failed */ }
                throw;
            }
            finally
            {
                Ambient.Value = previous;
                scope.Gate.Dispose();
            }
        });
    }

    /// <summary>Uses the sync transaction when one is open for this store, otherwise its own transaction which it commits.</summary>
    private async Task UseTransactionAsync(CancellationToken ct, Func<SqlConnection, SqlTransaction, CancellationToken, Task> body)
    {
        if (Ambient.Value is { } ambient && ReferenceEquals(ambient.Owner, this))
        {
            await ambient.Gate.WaitAsync(ct).ConfigureAwait(false);
            try { await body(ambient.Connection, ambient.Transaction, ct).ConfigureAwait(false); }
            finally { ambient.Gate.Release(); }
            return;
        }

        await using var connection = await OpenAsync(ct).ConfigureAwait(false);
        await using var transaction = (SqlTransaction)await connection.BeginTransactionAsync(ct).ConfigureAwait(false);
        await body(connection, transaction, ct).ConfigureAwait(false);
        await transaction.CommitAsync(ct).ConfigureAwait(false);
    }

    private SqlCommand Cmd(SqlConnection c, SqlTransaction? t, string sql, IEnumerable<(string, object?)> ps)
    {
        var cmd = new SqlCommand(sql, c, t) { CommandTimeout = CommandTimeoutSeconds };
        foreach (var (n, v) in ps)
        {
            switch (v)
            {
                case byte[] b: cmd.Parameters.Add(n, SqlDbType.VarBinary, -1).Value = b; break;
                case string s: cmd.Parameters.Add(n, SqlDbType.NVarChar, s.Length > 4000 ? -1 : 4000).Value = s; break;
                default: cmd.Parameters.AddWithValue(n, v ?? DBNull.Value); break;
            }
        }
        return cmd;
    }

    private SqlCommand Cmd(SqlConnection c, SqlTransaction? t, string sql, params (string, object?)[] ps) => Cmd(c, t, sql, (IEnumerable<(string, object?)>)ps);

    private async Task<int> ExecAsync(SqlConnection c, SqlTransaction? t, string sql, CancellationToken ct, params (string, object?)[] ps)
    { await using var cmd = Cmd(c, t, sql, ps); return await cmd.ExecuteNonQueryAsync(ct).ConfigureAwait(false); }

    private async Task<object?> ScalarAsync(SqlConnection c, SqlTransaction? t, string sql, CancellationToken ct, params (string, object?)[] ps)
    { await using var cmd = Cmd(c, t, sql, ps); var v = await cmd.ExecuteScalarAsync(ct).ConfigureAwait(false); return v is DBNull ? null : v; }

    static readonly JsonSerializerOptions Json = new() { WriteIndented = false };

    /// <summary>The fields as stored: everything except the ID (the ID is the row key) and SharePoint's OData annotations.</summary>
    public static string FieldsJson(IEnumerable<KeyValuePair<string, object?>> fields)
    {
        var d = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        foreach (var (k, v) in fields)
            if (!IsKeyField(k)) d[k] = v is JsonElement je ? je.Clone() : v;
        return JsonSerializer.Serialize(d, Json);
    }

    static bool IsKeyField(string k) => string.Equals(k, "ID", StringComparison.OrdinalIgnoreCase) || k.StartsWith("@odata", StringComparison.OrdinalIgnoreCase);

    /// <summary>Back to the value types the SharePoint store gives (text, whole numbers as long, other numbers as double, true/false).</summary>
    public static Dictionary<string, object?> ReadFields(string json, int id)
    {
        var row = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        using var doc = JsonDocument.Parse(json);
        foreach (var p in doc.RootElement.EnumerateObject()) row[p.Name] = Value(p.Value);
        row["ID"] = id.ToString(CultureInfo.InvariantCulture);
        return row;
    }

    static object? Value(JsonElement v) => v.ValueKind switch
    {
        JsonValueKind.Null or JsonValueKind.Undefined => null,
        JsonValueKind.String => v.GetString(),
        JsonValueKind.True => true,
        JsonValueKind.False => false,
        JsonValueKind.Number when v.TryGetInt64(out var l) => l,
        JsonValueKind.Number => v.GetDouble(),
        _ => v.ToString(),
    };

    public static int? IdOf(object? id) =>
        id switch
        {
            int i => i,
            long l when l is > 0 and <= int.MaxValue => (int)l,
            _ => int.TryParse(Convert.ToString(id, CultureInfo.InvariantCulture), NumberStyles.Integer, CultureInfo.InvariantCulture, out var n) ? n : null,
        };

    // ---------- lists ----------

    public Task<IReadOnlyList<string>> GetExistingTitlesAsync(CancellationToken cancellationToken = default) => Guarded<IReadOnlyList<string>>(async () =>
    {
        await using var c = await OpenAsync(cancellationToken);
        await using var cmd = Cmd(c, null, "SELECT Title FROM dbo.SrLists ORDER BY Title");
        await using var r = await cmd.ExecuteReaderAsync(cancellationToken);
        var all = new List<string>();
        while (await r.ReadAsync(cancellationToken)) all.Add(r.GetString(0));
        return all;
    });

    public Task<bool> ExistsAsync(string title, CancellationToken cancellationToken = default) => Guarded(async () =>
    {
        await using var c = await OpenAsync(cancellationToken);
        return await ScalarAsync(c, null, "SELECT 1 FROM dbo.SrLists WHERE Title = @t", cancellationToken, ("@t", title)) is not null;
    });

    public Task CreateListAsync(ListDefinition definition, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(definition);
        var columns = definition.Columns.Select(c => new StoredColumn { DisplayName = c.DisplayName, InternalName = c.InternalName, Type = c.Type.ToString(), Indexed = c.Indexed }).ToList();
        return CreateAsync(definition.Title, false, columns, cancellationToken);
    }

    public Task CreateLibraryAsync(LibraryDefinition definition, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(definition);
        return CreateAsync(definition.Title, true, [], cancellationToken);
    }

    private Task CreateAsync(string title, bool library, List<StoredColumn> columns, CancellationToken ct) => Guarded(async () =>
    {
        if (string.IsNullOrWhiteSpace(title) || title.Length > 255) throw new ArgumentException("A list title of 1 to 255 characters is needed.", nameof(title));
        await using var c = await OpenAsync(ct);
        var n = await ExecAsync(c, null, """
            IF NOT EXISTS (SELECT 1 FROM dbo.SrLists WITH (UPDLOCK, HOLDLOCK) WHERE Title = @t)
                INSERT INTO dbo.SrLists(Title, IsLibrary, ColumnsJson, NextId) VALUES(@t, @l, @c, 1)
            """, ct, ("@t", title), ("@l", library), ("@c", JsonSerializer.Serialize(columns, Json)));
        if (n <= 0) throw new InvalidOperationException($"{(library ? "Library" : "List")} '{title}' already exists and must not be altered.");
    });

    public Task SeedItemsAsync(string listTitle, IReadOnlyList<SeedItem> items, CancellationToken cancellationToken = default) =>
        AddRowsAsync(listTitle, items.Select(i => (IEnumerable<KeyValuePair<string, object?>>)i.Fields).ToList(), $"Cannot seed '{listTitle}' because it does not exist.", cancellationToken);

    public Task AddItemsAsync(string listTitle, IReadOnlyList<IReadOnlyDictionary<string, object?>> items, CancellationToken cancellationToken = default) =>
        AddRowsAsync(listTitle, items.Select(i => (IEnumerable<KeyValuePair<string, object?>>)i).ToList(), $"Cannot add items to '{listTitle}' because it does not exist.", cancellationToken);

    /// <summary>New items get the next IDs of the list (as SharePoint gives them), all in one transaction.</summary>
    private Task AddRowsAsync(string listTitle, IReadOnlyList<IEnumerable<KeyValuePair<string, object?>>> rows, string missing, CancellationToken ct) => Guarded(() =>
        UseTransactionAsync(ct, async (c, t, token) =>
        {
            var start = await ScalarAsync(c, t, "UPDATE dbo.SrLists SET NextId = NextId + @n OUTPUT deleted.NextId WHERE Title = @t", token, ("@n", rows.Count), ("@t", listTitle))
                        ?? throw new InvalidOperationException(missing);
            var first = Convert.ToInt32(start, CultureInfo.InvariantCulture);
            await InsertItemsAsync(c, t, listTitle, rows.Select((r, i) => (first + i, FieldsJson(r))).ToList(), token);
        }));

    private async Task InsertItemsAsync(SqlConnection c, SqlTransaction t, string listTitle, IReadOnlyList<(int Id, string Json)> rows, CancellationToken ct)
    {
        foreach (var chunk in rows.Chunk(BatchRows))
        {
            var ps = new List<(string, object?)> { ("@t", listTitle) };
            var values = new List<string>();
            for (var i = 0; i < chunk.Length; i++)
            {
                values.Add($"(@t, @i{i}, @f{i}, SYSDATETIMEOFFSET())");
                ps.Add(($"@i{i}", chunk[i].Id)); ps.Add(($"@f{i}", chunk[i].Json));
            }
            await using var cmd = Cmd(c, t, "INSERT INTO dbo.SrItems(ListTitle, ItemId, FieldsJson, UpdatedUtc) VALUES " + string.Join(", ", values), ps);
            await cmd.ExecuteNonQueryAsync(ct);
        }
    }

    public Task<IReadOnlyList<IReadOnlyDictionary<string, object?>>> GetItemsAsync(string listTitle, CancellationToken cancellationToken = default) =>
        Guarded<IReadOnlyList<IReadOnlyDictionary<string, object?>>>(async () =>
        {
            await using var c = await OpenAsync(cancellationToken);
            return (await ReadItemsAsync(c, null, listTitle, cancellationToken)).Select(r => (IReadOnlyDictionary<string, object?>)r).ToList();
        });

    private async Task<List<Dictionary<string, object?>>> ReadItemsAsync(SqlConnection c, SqlTransaction? t, string listTitle, CancellationToken ct)
    {
        await using var cmd = Cmd(c, t, "SELECT ItemId, FieldsJson FROM dbo.SrItems WHERE ListTitle = @t ORDER BY ItemId", ("@t", listTitle));
        await using var r = await cmd.ExecuteReaderAsync(ct);
        var all = new List<Dictionary<string, object?>>();
        while (await r.ReadAsync(ct)) all.Add(ReadFields(r.GetString(1), r.GetInt32(0)));
        return all;
    }

    public Task<StoredList?> GetListAsync(string title, CancellationToken cancellationToken = default) => Guarded(async () =>
    {
        await using var c = await OpenAsync(cancellationToken);
        await using var t = (SqlTransaction)await c.BeginTransactionAsync(IsolationLevel.ReadCommitted, cancellationToken);
        StoredList? list = null;
        await using (var cmd = Cmd(c, t, "SELECT Title, IsLibrary, ColumnsJson, NextId FROM dbo.SrLists WHERE Title = @t", ("@t", title)))
        await using (var r = await cmd.ExecuteReaderAsync(cancellationToken))
            if (await r.ReadAsync(cancellationToken))
                list = new StoredList { Title = r.GetString(0), IsLibrary = r.GetBoolean(1), Columns = JsonSerializer.Deserialize<List<StoredColumn>>(r.GetString(2), Json) ?? [], NextId = r.GetInt32(3) };
        if (list is not null) list.Items = await ReadItemsAsync(c, t, title, cancellationToken);
        await t.CommitAsync(cancellationToken);
        return list;
    });

    public Task UpdateItemFieldsAsync(string listTitle, object itemId, IReadOnlyDictionary<string, object?> fields, CancellationToken cancellationToken = default) =>
        UpdateItemsAsync(listTitle, [(itemId, fields)], cancellationToken);

    /// <summary>Merges the given fields into each item (other fields are kept), all in one transaction. A missing list or item stops the
    /// whole batch and nothing is saved.</summary>
    public Task UpdateItemsAsync(string listTitle, IReadOnlyList<(object Id, IReadOnlyDictionary<string, object?> Fields)> updates, CancellationToken cancellationToken = default)
    {
        if (updates.Count == 0) return Task.CompletedTask;
        return Guarded(() => UseTransactionAsync(cancellationToken, async (c, t, ct) =>
        {
            if (await ScalarAsync(c, t, "SELECT 1 FROM dbo.SrLists WITH (UPDLOCK) WHERE Title = @t", ct, ("@t", listTitle)) is null)
                throw new InvalidOperationException($"Cannot update '{listTitle}' because it does not exist.");
            var ids = updates.Select(u => IdOf(u.Id) ?? throw new InvalidOperationException($"Item {u.Id} was not found in '{listTitle}'.")).Distinct().ToList();
            var current = new Dictionary<int, Dictionary<string, object?>>();
            foreach (var chunk in ids.Chunk(BatchRows))
            {
                var ps = new List<(string, object?)> { ("@t", listTitle) };
                ps.AddRange(chunk.Select((id, i) => ($"@i{i}", (object?)id)));
                await using var cmd = Cmd(c, t, $"SELECT ItemId, FieldsJson FROM dbo.SrItems WITH (UPDLOCK) WHERE ListTitle = @t AND ItemId IN ({string.Join(", ", chunk.Select((_, i) => "@i" + i))})", ps);
                await using var r = await cmd.ExecuteReaderAsync(ct);
                while (await r.ReadAsync(ct)) current[r.GetInt32(0)] = ReadFields(r.GetString(1), r.GetInt32(0));
            }
            foreach (var u in updates)
            {
                var id = IdOf(u.Id)!.Value;
                if (!current.TryGetValue(id, out var row)) throw new InvalidOperationException($"Item {u.Id} was not found in '{listTitle}'.");
                foreach (var (k, v) in u.Fields) if (!IsKeyField(k)) row[k] = v;
            }
            foreach (var chunk in current.Chunk(BatchRows))
            {
                var ps = new List<(string, object?)> { ("@t", listTitle) };
                var sql = new System.Text.StringBuilder();
                for (var i = 0; i < chunk.Length; i++)
                {
                    sql.Append($"UPDATE dbo.SrItems SET FieldsJson = @f{i}, UpdatedUtc = SYSDATETIMEOFFSET() WHERE ListTitle = @t AND ItemId = @i{i};\n");
                    ps.Add(($"@i{i}", chunk[i].Key)); ps.Add(($"@f{i}", FieldsJson(chunk[i].Value)));
                }
                await using var cmd = Cmd(c, t, sql.ToString(), ps);
                await cmd.ExecuteNonQueryAsync(ct);
            }
        }));
    }

    public Task DeleteItemsAsync(string listTitle, IReadOnlyList<object> itemIds, CancellationToken cancellationToken = default)
    {
        var ids = itemIds.Select(IdOf).OfType<int>().Distinct().ToList();
        if (ids.Count == 0) return Task.CompletedTask;
        return Guarded(() => UseTransactionAsync(cancellationToken, async (c, t, ct) =>
        {
            foreach (var chunk in ids.Chunk(BatchRows))
            {
                var ps = new List<(string, object?)> { ("@t", listTitle) };
                ps.AddRange(chunk.Select((id, i) => ($"@i{i}", (object?)id)));
                await using var cmd = Cmd(c, t, $"DELETE FROM dbo.SrItems WHERE ListTitle = @t AND ItemId IN ({string.Join(", ", chunk.Select((_, i) => "@i" + i))})", ps);
                await cmd.ExecuteNonQueryAsync(ct);
            }
        }));
    }

    // ---------- libraries ----------

    /// <summary>Null when the name is allowed, otherwise why not (the SharePoint library rules the Graph upload enforces).</summary>
    public static string? FileNameProblem(string? name)
    {
        if (string.IsNullOrWhiteSpace(name)) return "A file name is needed.";
        if (name.Length > MaxFileNameLength) return $"The file name is longer than {MaxFileNameLength} characters.";
        if (name.IndexOfAny(BadFileChars) >= 0) return "A file name can't contain \" * : < > ? / \\ or |.";
        if (name != name.Trim() || name.EndsWith('.')) return "A file name can't start or end with a space or end with a full stop.";
        return null;
    }

    /// <summary>Null when the file can be kept, otherwise why not. The size limit is the Hub's SharePoint upload limit (250 MB).</summary>
    public static string? SizeProblem(string name, long bytes) =>
        bytes > MaxFileBytes ? $"{name} is {bytes / (1024.0 * 1024):0.#} MB. Library files can be up to {MaxFileBytes / (1024 * 1024)} MB, the same as SharePoint, so it was not saved." : null;

    private async Task RequireLibraryAsync(SqlConnection c, SqlTransaction? t, string libraryTitle, CancellationToken ct)
    {
        if (await ScalarAsync(c, t, "SELECT IsLibrary FROM dbo.SrLists WHERE Title = @t", ct, ("@t", libraryTitle)) is not true)
            throw new InvalidOperationException($"The document library '{libraryTitle}' was not found. The Owner can create it with Set up SQL Server.");
    }

    public Task EnsureLibraryFolderAsync(string libraryTitle, string folderName, CancellationToken cancellationToken = default) => Guarded(async () =>
    {
        var folder = LeaFolderNames.Sanitize(folderName);
        await using var c = await OpenAsync(cancellationToken);
        await RequireLibraryAsync(c, null, libraryTitle, cancellationToken);
        await EnsureFolderAsync(c, null, libraryTitle, folder, cancellationToken);
    });

    private Task<int> EnsureFolderAsync(SqlConnection c, SqlTransaction? t, string libraryTitle, string folder, CancellationToken ct) =>
        ExecAsync(c, t, """
            IF NOT EXISTS (SELECT 1 FROM dbo.SrFolders WITH (UPDLOCK, HOLDLOCK) WHERE LibraryTitle = @l AND FolderName = @f)
                INSERT INTO dbo.SrFolders(LibraryTitle, FolderName, CreatedUtc) VALUES(@l, @f, SYSDATETIMEOFFSET())
            """, ct, ("@l", libraryTitle), ("@f", folder));

    public Task SaveLibraryFileAsync(string libraryTitle, string fileName, byte[] content, CancellationToken cancellationToken = default) =>
        SaveAsync(libraryTitle, "", fileName, content, cancellationToken);

    public Task SaveLibraryFileInFolderAsync(string libraryTitle, string folderName, string fileName, byte[] content, CancellationToken cancellationToken = default) =>
        SaveAsync(libraryTitle, LeaFolderNames.Sanitize(folderName), fileName, content, cancellationToken);

    private Task SaveAsync(string libraryTitle, string folder, string fileName, byte[] content, CancellationToken ct)
    {
        ArgumentNullException.ThrowIfNull(content);
        var name = Path.GetFileName(fileName ?? "");
        if (FileNameProblem(name) is { } bad) throw new ArgumentException(bad, nameof(fileName));
        if (SizeProblem(name, content.LongLength) is { } big) throw new SqlLibraryFileRefusedException(big);
        var path = folder.Length == 0 ? name : folder + "/" + name;
        if (path.Length > MaxPathLength) throw new ArgumentException($"The folder and file name together are longer than {MaxPathLength} characters.", nameof(fileName));
        return Guarded(async () =>
        {
            await using var c = await OpenAsync(ct);
            await using var t = (SqlTransaction)await c.BeginTransactionAsync(ct);
            await RequireLibraryAsync(c, t, libraryTitle, ct);
            if (folder.Length > 0) await EnsureFolderAsync(c, t, libraryTitle, folder, ct);
            // One signature and one logo: a new one replaces the old one whatever its file type (as the local store does).
            if (folder.Length == 0 && OnePerLibraryPrefix(name) is { } prefix)
                await ExecAsync(c, t, "DELETE FROM dbo.SrFiles WHERE LibraryTitle = @l AND FolderName = N'' AND LEFT(FileName, @n) = @p AND FileName <> @name",
                    ct, ("@l", libraryTitle), ("@n", prefix.Length), ("@p", prefix), ("@name", name));
            await WriteFileAsync(c, t, libraryTitle, folder, name, content, ct);
            await t.CommitAsync(ct);
        });
    }

    static string? OnePerLibraryPrefix(string name) =>
        name.StartsWith(SharePointSchema.LogoFilePrefix + ".", StringComparison.OrdinalIgnoreCase) ? SharePointSchema.LogoFilePrefix + "."
        : name.StartsWith(SharePointSchema.SignatureFilePrefix + ".", StringComparison.OrdinalIgnoreCase) ? SharePointSchema.SignatureFilePrefix + "."
        : null;

    private Task<int> WriteFileAsync(SqlConnection c, SqlTransaction t, string libraryTitle, string folder, string name, byte[] content, CancellationToken ct)
    {
        var path = folder.Length == 0 ? name : folder + "/" + name;
        return ExecAsync(c, t, """
            UPDATE dbo.SrFiles WITH (UPDLOCK, HOLDLOCK) SET Content = @c, SizeBytes = @s, Sha256 = @h, SavedUtc = SYSDATETIMEOFFSET(), SavedBy = @u, FileName = @n, FolderName = @f
                WHERE LibraryTitle = @l AND FilePath = @p;
            IF @@ROWCOUNT = 0
                INSERT INTO dbo.SrFiles(LibraryTitle, FilePath, FolderName, FileName, Content, SizeBytes, Sha256, SavedUtc, SavedBy)
                VALUES(@l, @p, @f, @n, @c, @s, @h, SYSDATETIMEOFFSET(), @u);
            """, ct, ("@l", libraryTitle), ("@p", path), ("@f", folder), ("@n", name), ("@c", content), ("@s", content.LongLength), ("@h", SHA256.HashData(content)), ("@u", Trunc(_user(), 256)));
    }

    static string Trunc(string? s, int n) => s is null ? "" : s.Length <= n ? s : s[..n];

    /// <summary>A file at the top of the library by exact name, otherwise the newest top-level file whose name starts with the text.
    /// Null when there is none (or the library is not there).</summary>
    public Task<LibraryFile?> TryReadLibraryFileAsync(string libraryTitle, string fileNameOrPrefix, CancellationToken cancellationToken = default)
    {
        var safe = Path.GetFileName(fileNameOrPrefix ?? "");
        if (string.IsNullOrWhiteSpace(safe)) return Task.FromResult<LibraryFile?>(null);
        return Guarded(async () =>
        {
            await using var c = await OpenAsync(cancellationToken);
            await using var cmd = Cmd(c, null, """
                SELECT TOP (1) FileName, Content FROM dbo.SrFiles
                WHERE LibraryTitle = @l AND FolderName = N'' AND (FileName = @n OR LEFT(FileName, @len) = @n)
                ORDER BY CASE WHEN FileName = @n THEN 0 ELSE 1 END, SavedUtc DESC
                """, ("@l", libraryTitle), ("@n", safe), ("@len", safe.Length));
            await using var r = await cmd.ExecuteReaderAsync(CommandBehavior.SequentialAccess, cancellationToken);
            if (!await r.ReadAsync(cancellationToken)) return (LibraryFile?)null;
            var name = r.GetString(0);
            return new LibraryFile { FileName = name, Content = (byte[])r[1] };
        });
    }

    public Task DeleteLibraryFileAsync(string libraryTitle, string fileName, CancellationToken cancellationToken = default)
    {
        var safe = Path.GetFileName(fileName ?? "");
        if (string.IsNullOrWhiteSpace(safe)) return Task.CompletedTask;
        return Guarded(async () =>
        {
            await using var c = await OpenAsync(cancellationToken);
            await ExecAsync(c, null, "DELETE FROM dbo.SrFiles WHERE LibraryTitle = @l AND FolderName = N'' AND FileName = @n", cancellationToken, ("@l", libraryTitle), ("@n", safe));
        });
    }

    public Task<IReadOnlyList<LibraryEntry>> ListLibraryAsync(string libraryTitle, CancellationToken cancellationToken = default) => Guarded<IReadOnlyList<LibraryEntry>>(async () =>
    {
        await using var c = await OpenAsync(cancellationToken);
        var all = new List<LibraryEntry>();
        await using (var cmd = Cmd(c, null, "SELECT FolderName FROM dbo.SrFolders WHERE LibraryTitle = @l ORDER BY FolderName", ("@l", libraryTitle)))
        await using (var r = await cmd.ExecuteReaderAsync(cancellationToken))
            while (await r.ReadAsync(cancellationToken)) all.Add(new LibraryEntry(r.GetString(0), true, 0));
        await using (var cmd = Cmd(c, null, "SELECT FilePath, SizeBytes FROM dbo.SrFiles WHERE LibraryTitle = @l ORDER BY FilePath", ("@l", libraryTitle)))
        await using (var r = await cmd.ExecuteReaderAsync(cancellationToken))
            while (await r.ReadAsync(cancellationToken)) all.Add(new LibraryEntry(r.GetString(0), false, r.GetInt64(1)));
        return all;
    });

    public Task<LibraryFile?> ReadLibraryPathAsync(string libraryTitle, string path, CancellationToken cancellationToken = default) => Guarded(async () =>
    {
        await using var c = await OpenAsync(cancellationToken);
        var bytes = await ScalarAsync(c, null, "SELECT Content FROM dbo.SrFiles WHERE LibraryTitle = @l AND FilePath = @p", cancellationToken, ("@l", libraryTitle), ("@p", path));
        return bytes is byte[] b ? new LibraryFile { FileName = path, Content = b } : null;
    });

    // ---------- counts and the copy ----------

    /// <summary>Row counts for Health and the copy check.</summary>
    public Task<SrSqlCounts> CountsAsync(CancellationToken cancellationToken = default) => Guarded(async () =>
    {
        await using var c = await OpenAsync(cancellationToken);
        var lists = 0; var libraries = 0;
        await using (var cmd = Cmd(c, null, "SELECT IsLibrary, COUNT(*) FROM dbo.SrLists GROUP BY IsLibrary"))
        await using (var r = await cmd.ExecuteReaderAsync(cancellationToken))
            while (await r.ReadAsync(cancellationToken)) { if (r.GetBoolean(0)) libraries = r.GetInt32(1); else lists = r.GetInt32(1); }
        var items = await GroupCountsAsync(c, null, "SELECT ListTitle, COUNT_BIG(*) FROM dbo.SrItems GROUP BY ListTitle", cancellationToken);
        var files = await FileTotalsAsync(c, null, cancellationToken);
        return new SrSqlCounts(lists, libraries, items, files);
    });

    private async Task<Dictionary<string, long>> GroupCountsAsync(SqlConnection c, SqlTransaction? t, string sql, CancellationToken ct)
    {
        var d = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
        await using var cmd = Cmd(c, t, sql);
        await using var r = await cmd.ExecuteReaderAsync(ct);
        while (await r.ReadAsync(ct)) d[r.GetString(0)] = r.GetInt64(1);
        return d;
    }

    private async Task<Dictionary<string, (long Files, long Bytes)>> FileTotalsAsync(SqlConnection c, SqlTransaction? t, CancellationToken ct)
    {
        var d = new Dictionary<string, (long, long)>(StringComparer.OrdinalIgnoreCase);
        await using var cmd = Cmd(c, t, "SELECT LibraryTitle, COUNT_BIG(*), ISNULL(SUM(SizeBytes), 0) FROM dbo.SrFiles GROUP BY LibraryTitle");
        await using var r = await cmd.ExecuteReaderAsync(ct);
        while (await r.ReadAsync(ct)) d[r.GetString(0)] = (r.GetInt64(1), r.GetInt64(2));
        return d;
    }

    /// <summary>Copy SharePoint data to SQL: replaces every Student Reporting row in SQL with the given copy in ONE transaction, checks
    /// the counts, every file's SHA-256 and size inside that transaction, and commits only when all match. On any difference nothing
    /// is kept and <see cref="SrCopyMismatchException"/> says what differed.</summary>
    public Task ReplaceAllAsync(SrCopySnapshot copy, CancellationToken cancellationToken = default) => Guarded(async () =>
    {
        var ct = cancellationToken;
        await using var c = await OpenAsync(ct);
        await using var t = (SqlTransaction)await c.BeginTransactionAsync(IsolationLevel.Serializable, ct);
        foreach (var table in new[] { "SrFiles", "SrFolders", "SrItems", "SrLists" })
            await ExecAsync(c, t, $"DELETE FROM dbo.{table}", ct);
        foreach (var l in copy.Lists)
        {
            var keep = new HashSet<int>();
            var rows = new List<(int, string)>();
            var pending = new List<IReadOnlyDictionary<string, object?>>();
            foreach (var item in l.Items)
            {
                if (item.TryGetValue("ID", out var raw) && IdOf(raw) is { } id && id > 0 && keep.Add(id)) rows.Add((id, FieldsJson(item)));
                else pending.Add(item);
            }
            var next = Math.Max(l.NextId, (keep.Count == 0 ? 0 : keep.Max()) + 1);
            foreach (var item in pending) rows.Add((next++, FieldsJson(item)));
            await ExecAsync(c, t, "INSERT INTO dbo.SrLists(Title, IsLibrary, ColumnsJson, NextId) VALUES(@t, @l, @c, @n)", ct,
                ("@t", l.Title), ("@l", l.IsLibrary), ("@c", JsonSerializer.Serialize(l.Columns, Json)), ("@n", next));
            await InsertItemsAsync(c, t, l.Title, rows, ct);
            foreach (var folder in l.Folders.Distinct(StringComparer.OrdinalIgnoreCase))
                await EnsureFolderAsync(c, t, l.Title, folder, ct);
            foreach (var f in l.Files)
            {
                var slash = f.Path.LastIndexOf('/');
                var folder = slash < 0 ? "" : f.Path[..slash];
                var name = slash < 0 ? f.Path : f.Path[(slash + 1)..];
                if (folder.Length > 0) await EnsureFolderAsync(c, t, l.Title, folder, ct);
                await WriteFileAsync(c, t, l.Title, folder, name, f.Content, ct);
            }
        }

        // The check, inside the same transaction: list items, library files, sizes and SHA-256 of every file.
        var problems = new List<string>();
        var items = await GroupCountsAsync(c, t, "SELECT ListTitle, COUNT_BIG(*) FROM dbo.SrItems GROUP BY ListTitle", ct);
        foreach (var l in copy.Lists)
        {
            var have = items.GetValueOrDefault(l.Title);
            if (have != l.Items.Count) problems.Add($"{l.Title}: {l.Items.Count} item(s) in SharePoint, {have} in SQL.");
        }
        var hashes = new Dictionary<string, (long Size, byte[] Sha)>(StringComparer.OrdinalIgnoreCase);
        await using (var cmd = Cmd(c, t, "SELECT LibraryTitle, FilePath, SizeBytes, Sha256 FROM dbo.SrFiles"))
        await using (var r = await cmd.ExecuteReaderAsync(ct))
            while (await r.ReadAsync(ct)) hashes[r.GetString(0) + "|" + r.GetString(1)] = (r.GetInt64(2), (byte[])r[3]);
        foreach (var l in copy.Lists)
            foreach (var f in l.Files)
                if (!hashes.TryGetValue(l.Title + "|" + f.Path, out var h) || h.Size != f.Content.LongLength || !h.Sha.AsSpan().SequenceEqual(SHA256.HashData(f.Content)))
                    problems.Add($"{l.Title}/{f.Path}: the file in SQL does not match SharePoint.");
        var expectedFiles = copy.Lists.Sum(l => l.Files.Count);
        if (hashes.Count != expectedFiles) problems.Add($"{expectedFiles} file(s) in SharePoint, {hashes.Count} in SQL.");
        if (problems.Count > 0) { await t.RollbackAsync(ct); throw new SrCopyMismatchException(problems); }
        await t.CommitAsync(ct);
    });
}

/// <summary>Student Reporting rows in SQL: lists and libraries, items per list, and files and bytes per library.</summary>
public sealed record SrSqlCounts(int Lists, int Libraries, IReadOnlyDictionary<string, long> ItemsByList, IReadOnlyDictionary<string, (long Files, long Bytes)> FilesByLibrary)
{
    public long Items => ItemsByList.Values.Sum();
    public long Files => FilesByLibrary.Values.Sum(v => v.Files);
    public long Bytes => FilesByLibrary.Values.Sum(v => v.Bytes);
}

/// <summary>What Copy SharePoint data to SQL read from SharePoint, ready to write.</summary>
public sealed record SrCopySnapshot(IReadOnlyList<SrCopyList> Lists);

public sealed record SrCopyList(string Title, bool IsLibrary, IReadOnlyList<StoredColumn> Columns, int NextId,
    IReadOnlyList<IReadOnlyDictionary<string, object?>> Items, IReadOnlyList<string> Folders, IReadOnlyList<SrCopyFile> Files);

public sealed record SrCopyFile(string Path, byte[] Content);

public sealed class SrCopyMismatchException(IReadOnlyList<string> problems)
    : Exception("The Student Reporting copy did not match SharePoint, so nothing was kept in SQL. " + string.Join(" ", problems.Take(10)) + (problems.Count > 10 ? $" ({problems.Count - 10} more)" : ""))
{
    public IReadOnlyList<string> Problems { get; } = problems;
}

/// <summary>One line per list or library in the copy report.</summary>
public sealed record SrCopyLine(string Title, bool IsLibrary, long SharePoint, long Sql, long Bytes = 0)
{
    public bool Matches => SharePoint == Sql;
    public string Text => IsLibrary
        ? $"{Title}: {SharePoint} file(s) in SharePoint, {Sql} in SQL ({Bytes / 1024.0:0.#} KB)"
        : $"{Title}: {SharePoint} item(s) in SharePoint, {Sql} in SQL";
}

public sealed record SrCopyReport(IReadOnlyList<SrCopyLine> Lines)
{
    public bool Ok => Lines.All(l => l.Matches);
    public long Items => Lines.Where(l => !l.IsLibrary).Sum(l => l.Sql);
    public long Files => Lines.Where(l => l.IsLibrary).Sum(l => l.Sql);
    public string Summary => $"Student Reporting: {Lines.Count(l => !l.IsLibrary)} list(s) with {Items} item(s) and {Lines.Count(l => l.IsLibrary)} librar{(Lines.Count(l => l.IsLibrary) == 1 ? "y" : "ies")} with {Files} file(s) copied and checked." +
        Environment.NewLine + string.Join(Environment.NewLine, Lines.Select(l => l.Text));
}

/// <summary>2.0.0: Copy SharePoint data to SQL, Student Reporting part. Reads the SAR_ lists and libraries from SharePoint (read only,
/// nothing there is changed), writes them to SQL in one transaction (<see cref="SqlServerSiteStore.ReplaceAllAsync"/>), then counts again
/// from SQL. Item IDs are kept, so links by ID still work.</summary>
public static class StudentReportingSqlCopy
{
    /// <summary>The titles copied: every SAR_ list and library on the site, and the ones the Student Reporting schema names.</summary>
    public static bool IsStudentReportingTitle(string title) =>
        title.StartsWith(SharePointSchema.ListPrefix, StringComparison.OrdinalIgnoreCase) || SharePointSchema.RequiredTitles.Contains(title, StringComparer.OrdinalIgnoreCase);

    public static async Task<SrCopySnapshot> ReadAsync(ISiteStore source, IProgress<string>? progress = null, CancellationToken ct = default)
    {
        var lists = new List<SrCopyList>();
        var titles = (await source.GetExistingTitlesAsync(ct)).Where(IsStudentReportingTitle).Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(t => t, StringComparer.OrdinalIgnoreCase).ToList();
        foreach (var title in titles)
        {
            ct.ThrowIfCancellationRequested();
            var def = SharePointSchema.FindList(title);
            var lib = SharePointSchema.FindLibrary(title) is not null;
            StoredList? stored = null;
            if (def is null && !lib) { stored = await source.GetListAsync(title, ct); lib = stored?.IsLibrary == true; }
            if (lib)
            {
                progress?.Report($"Reading the files in {title}…");
                if (source is not ILibraryFileSource files) throw new InvalidOperationException($"The files in {title} can't be listed on this connection, so nothing was copied.");
                var entries = await files.ListLibraryAsync(title, ct);
                var copied = new List<SrCopyFile>();
                foreach (var e in entries.Where(e => !e.IsFolder))
                {
                    var name = e.Path.Split('/')[^1];
                    if (SqlServerSiteStore.SizeProblem(name, e.Size) is { } big) throw new SqlLibraryFileRefusedException($"{title}/{e.Path}: {big}");
                    var f = await files.ReadLibraryPathAsync(title, e.Path, ct) ?? throw new InvalidOperationException($"{title}/{e.Path} could not be read from SharePoint, so nothing was copied.");
                    if (SqlServerSiteStore.SizeProblem(name, f.Content.LongLength) is { } big2) throw new SqlLibraryFileRefusedException($"{title}/{e.Path}: {big2}");
                    copied.Add(new SrCopyFile(e.Path, f.Content));
                }
                lists.Add(new SrCopyList(title, true, [], 1, [], entries.Where(e => e.IsFolder).Select(e => e.Path).ToList(), copied));
            }
            else
            {
                progress?.Report($"Reading {title}…");
                var items = stored?.Items.Select(i => (IReadOnlyDictionary<string, object?>)i).ToList() ?? (await source.GetItemsAsync(title, ct)).ToList();
                var columns = def?.Columns.Select(c => new StoredColumn { DisplayName = c.DisplayName, InternalName = c.InternalName, Type = c.Type.ToString(), Indexed = c.Indexed }).ToList()
                              ?? stored?.Columns ?? [];
                lists.Add(new SrCopyList(title, false, columns, stored?.NextId ?? 1, items, [], []));
            }
        }
        return new SrCopySnapshot(lists);
    }

    /// <summary>Reads SharePoint, writes SQL in one transaction, then reads the counts back from SQL for the report.</summary>
    public static async Task<SrCopyReport> CopyAsync(ISiteStore source, SqlServerSiteStore dest, IProgress<string>? progress = null, CancellationToken ct = default)
    {
        var copy = await ReadAsync(source, progress, ct);
        progress?.Report("Writing Student Reporting to SQL Server and checking it…");
        await dest.ReplaceAllAsync(copy, ct);
        var counts = await dest.CountsAsync(ct);
        var lines = copy.Lists.Select(l => l.IsLibrary
            ? new SrCopyLine(l.Title, true, l.Files.Count, counts.FilesByLibrary.GetValueOrDefault(l.Title).Files, counts.FilesByLibrary.GetValueOrDefault(l.Title).Bytes)
            : new SrCopyLine(l.Title, false, l.Items.Count, counts.ItemsByList.GetValueOrDefault(l.Title))).ToList();
        var report = new SrCopyReport(lines);
        if (!report.Ok) throw new SrCopyMismatchException(lines.Where(l => !l.Matches).Select(l => l.Text).ToList());
        return report;
    }
}

/// <summary>2.0.0: Student Reporting on SQL Server with the app's own sign-in (Windows account), not a Microsoft sign-in.</summary>
public sealed class StudentReportingOwnLoginAuth(string upn) : VUSR.SharePoint.Core.IAuthService
{
    public bool IsSignedIn => true;
    public string? DisplayName => upn;
    public string? UserPrincipalName => upn;
    public string StatusLine => $"Signed in as {upn} (Electrotechnology Hub sign-in, SQL Server).";
    public Task<bool> SignInAsync(CancellationToken ct = default) => Task.FromResult(true);
    public Task SignOutAsync() => Task.CompletedTask;
    public Task<string?> GetAccessTokenAsync(CancellationToken ct = default) => Task.FromResult<string?>(null);
}
