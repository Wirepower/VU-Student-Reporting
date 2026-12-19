using System.Net.Sockets;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Microsoft.Data.SqlClient;

namespace VUSR.SharePoint.Core;

public enum SqlAuthMode { Windows, SqlLogin }

public sealed class SqlServerConnectionException(string message, Exception? inner = null) : IOException(message, inner);
public sealed class SqlServerNotSetUpException(string message) : InvalidOperationException(message);

public static class V4SqlSchema
{
    public const long MaxLibraryFileBytes = 250L * 1024 * 1024;
    public static readonly IReadOnlyList<string> StudentReportingTables = ["SrLists", "SrItems", "SrFolders", "SrFiles"];

    public static readonly IReadOnlyList<(string Name, string CreateSql)> TableDefinitions =
    [
        ("SrLists", """
            CREATE TABLE dbo.SrLists(
                Title nvarchar(255) NOT NULL CONSTRAINT PK_SrLists PRIMARY KEY,
                IsLibrary bit NOT NULL,
                ColumnsJson nvarchar(max) NOT NULL,
                NextId int NOT NULL,
                CreatedUtc datetimeoffset NOT NULL CONSTRAINT DF_SrLists_CreatedUtc DEFAULT SYSDATETIMEOFFSET())
            """),
        ("SrItems", """
            CREATE TABLE dbo.SrItems(
                ListTitle nvarchar(255) NOT NULL,
                ItemId int NOT NULL,
                FieldsJson nvarchar(max) NOT NULL,
                UpdatedUtc datetimeoffset NOT NULL,
                CONSTRAINT PK_SrItems PRIMARY KEY (ListTitle, ItemId))
            """),
        ("SrFolders", """
            CREATE TABLE dbo.SrFolders(
                LibraryTitle nvarchar(255) NOT NULL,
                FolderName nvarchar(255) NOT NULL,
                CreatedUtc datetimeoffset NOT NULL,
                CONSTRAINT PK_SrFolders PRIMARY KEY (LibraryTitle, FolderName))
            """),
        ("SrFiles", """
            CREATE TABLE dbo.SrFiles(
                LibraryTitle nvarchar(255) NOT NULL,
                FilePath nvarchar(400) NOT NULL,
                FolderName nvarchar(255) NOT NULL,
                FileName nvarchar(255) NOT NULL,
                Content varbinary(max) NOT NULL,
                SizeBytes bigint NOT NULL,
                Sha256 varbinary(32) NOT NULL,
                SavedUtc datetimeoffset NOT NULL,
                SavedBy nvarchar(256) NOT NULL,
                CONSTRAINT PK_SrFiles PRIMARY KEY (LibraryTitle, FilePath),
                CONSTRAINT CK_SrFiles_Size CHECK (SizeBytes >= 0 AND SizeBytes <= 262144000))
            """),
    ];

    public const string SrFilesFolderIndexSql =
        "IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_SrFiles_Folder' AND object_id = OBJECT_ID('dbo.SrFiles')) " +
        "CREATE INDEX IX_SrFiles_Folder ON dbo.SrFiles(LibraryTitle, FolderName) INCLUDE (FileName, SizeBytes, SavedUtc);";
}

/// <summary>
/// Standalone V4 SQL Server connection settings. Defaults to ElectrotechnologyHUB and
/// explicitly rejects ElectrotechnologyReports (V3.2's live database) so V3.2 is never touched.
/// Stored in %LOCALAPPDATA%\VUStudentReporting-V4\sql-connection.json (never holds a password).
/// </summary>
public sealed record V4SqlSettings
{
    public const string DefaultServer = "DEVSQLCENTRAL.AD.VU.EDU.AU";
    public const int DefaultPort = 1433;
    public const string DefaultDatabase = "ElectrotechnologyHUB";
    public const string BlockedV32Database = "ElectrotechnologyReports";

    public string Server { get; set; } = DefaultServer;
    public int Port { get; set; } = DefaultPort;
    public string Database { get; set; } = DefaultDatabase;
    public SqlAuthMode Authentication { get; set; } = SqlAuthMode.Windows;
    public string UserName { get; set; } = "";
    public bool Encrypt { get; set; } = true;
    public bool TrustServerCertificate { get; set; } = true;
    public int ConnectTimeout { get; set; } = 30;
    public bool UsesVpn { get; set; } = true;

    public string DataSource
    {
        get
        {
            var s = (Server ?? "").Trim();
            if (s.Length == 0 || Port <= 0 || s.Contains(',') || s.Contains('\\')) return s;
            return s + "," + Port;
        }
    }

    public (string Host, int? Port) Endpoint
    {
        get
        {
            var s = (Server ?? "").Trim();
            if (s.StartsWith("tcp:", StringComparison.OrdinalIgnoreCase)) s = s[4..];
            var comma = s.IndexOf(',');
            if (comma >= 0)
            {
                var p = int.TryParse(s[(comma + 1)..].Trim(), out var parsed) && parsed > 0 ? parsed : (int?)null;
                return (s[..comma].Trim(), p);
            }
            if (s.Contains('\\')) return (s.Split('\\')[0].Trim(), null);
            return (s, Port > 0 ? Port : DefaultPort);
        }
    }

    public static bool IsBlockedV32Database(string? database) =>
        string.Equals((database ?? "").Trim(), BlockedV32Database, StringComparison.OrdinalIgnoreCase);

    /// <summary>Returns null when valid, otherwise a clear user-facing validation message.</summary>
    public string? Validate()
    {
        if (string.IsNullOrWhiteSpace(Server))
            return "SQL Server name is required (for example " + DefaultServer + ").";
        if (Port < 0 || Port > 65535)
            return "SQL Server port must be between 0 and 65535 (default 1433).";
        if (string.IsNullOrWhiteSpace(Database))
            return "Database name is required (default " + DefaultDatabase + ").";
        if (IsBlockedV32Database(Database))
            return $"Database '{BlockedV32Database}' is V3.2's live database and is blocked in V4 to protect V3.2. Use '{DefaultDatabase}'.";
        if (Authentication == SqlAuthMode.SqlLogin && string.IsNullOrWhiteSpace(UserName))
            return "SQL login username is required when SQL Login authentication is selected.";
        return null;
    }

    public string ConnectionString(string? password = null, int? timeoutSeconds = null, string? databaseOverride = null)
    {
        var db = (databaseOverride ?? Database ?? "").Trim();
        if (IsBlockedV32Database(db))
            throw new InvalidOperationException(
                $"Database '{BlockedV32Database}' is V3.2's live database and is blocked in V4. Use '{DefaultDatabase}'.");

        var b = new SqlConnectionStringBuilder
        {
            DataSource = DataSource,
            InitialCatalog = string.IsNullOrWhiteSpace(db) ? DefaultDatabase : db,
            Encrypt = Encrypt,
            TrustServerCertificate = TrustServerCertificate,
            ConnectTimeout = timeoutSeconds ?? Math.Clamp(ConnectTimeout, 5, 120),
            ApplicationName = "VU Student Reporting V4",
            MultipleActiveResultSets = false
        };

        if (Authentication == SqlAuthMode.Windows)
        {
            b.IntegratedSecurity = true;
        }
        else
        {
            b.IntegratedSecurity = false;
            b.UserID = (UserName ?? "").Trim();
            b.Password = password ?? "";
        }
        return b.ConnectionString;
    }

    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        WriteIndented = true,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase
    };

    public static string SettingsFilePath => Path.Combine(AppPaths.LocalRoot, "sql-connection.json");
    public static string PasswordFilePath => Path.Combine(AppPaths.LocalRoot, "sql-password.dat");

    public static V4SqlSettings Load(string? path = null)
    {
        var file = path ?? SettingsFilePath;
        try
        {
            if (File.Exists(file))
            {
                var loaded = JsonSerializer.Deserialize<V4SqlSettings>(File.ReadAllText(file), JsonOptions);
                if (loaded is not null)
                {
                    if (IsBlockedV32Database(loaded.Database))
                        loaded.Database = DefaultDatabase;
                    return loaded;
                }
            }
        }
        catch { /* fall back to defaults */ }
        return new V4SqlSettings();
    }

    public void Save(string? path = null)
    {
        var error = Validate();
        if (error is not null) throw new InvalidOperationException(error);
        var file = path ?? SettingsFilePath;
        var dir = Path.GetDirectoryName(file);
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
        File.WriteAllText(file, JsonSerializer.Serialize(this, JsonOptions));
    }

    public static string? LoadSqlPassword(string? path = null)
    {
        var file = path ?? PasswordFilePath;
        try
        {
            if (!File.Exists(file)) return null;
            var raw = File.ReadAllBytes(file);
            if (raw.Length == 0) return null;
            if (OperatingSystem.IsWindows())
            {
                var plain = ProtectedData.Unprotect(raw, null, DataProtectionScope.CurrentUser);
                return Encoding.UTF8.GetString(plain);
            }
            return Encoding.UTF8.GetString(raw);
        }
        catch { return null; }
    }

    public static void SaveSqlPassword(string? password, string? path = null)
    {
        var file = path ?? PasswordFilePath;
        if (string.IsNullOrEmpty(password))
        {
            if (File.Exists(file)) File.Delete(file);
            return;
        }
        var dir = Path.GetDirectoryName(file);
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
        var bytes = Encoding.UTF8.GetBytes(password);
        var toWrite = OperatingSystem.IsWindows()
            ? ProtectedData.Protect(bytes, null, DataProtectionScope.CurrentUser)
            : bytes;
        File.WriteAllBytes(file, toWrite);
    }
}

public static class SqlErrors
{
    public static bool IsWindowsSignIn(int number, string message) =>
        number is 18452 or 18456 ||
        message.Contains("SSPI", StringComparison.OrdinalIgnoreCase) ||
        message.Contains("Kerberos", StringComparison.OrdinalIgnoreCase);

    public static string Plain(SqlException e, V4SqlSettings s)
    {
        if (e.Number == 4060)
            return $"Cannot open SQL database '{s.Database}' on '{s.Server}'. Check the database name and your permissions.";
        if (e.Number is 18456 or 18452)
            return s.Authentication == SqlAuthMode.Windows
                ? $"Windows sign-in to SQL Server '{s.Server}' failed. Ensure you are signed in with your VU domain account (or on VU VPN)."
                : $"SQL login to '{s.Server}' failed for user '{s.UserName}'. Check the username and password.";
        if (e.Number is -1 or 2 or 53 or 10060 or 10061 or 11001)
            return s.UsesVpn
                ? $"Could not reach SQL Server '{s.Server}' (port {s.Port}). Check that your VU VPN is connected and try again."
                : $"Could not reach SQL Server '{s.Server}' (port {s.Port}). Check the server name, port, and network connection.";
        return $"SQL Server error ({e.Number}): {e.Message}";
    }
}

public sealed record SqlTestResult(bool Ok, string Message, IReadOnlyList<string> MissingTables);

public static class SrSqlDiagnostics
{
    public static async Task<SqlTestResult> TestConnectionAsync(V4SqlSettings settings, string? password = null, CancellationToken ct = default)
    {
        var err = settings.Validate();
        if (err is not null) return new(false, err, []);

        try
        {
            await using var conn = new SqlConnection(settings.ConnectionString(password, timeoutSeconds: 10));
            await conn.OpenAsync(ct).ConfigureAwait(false);

            var existing = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            await using (var cmd = new SqlCommand("SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA = 'dbo'", conn))
            await using (var r = await cmd.ExecuteReaderAsync(ct).ConfigureAwait(false))
            {
                while (await r.ReadAsync(ct).ConfigureAwait(false))
                    existing.Add(r.GetString(0));
            }

            var missing = V4SqlSchema.StudentReportingTables.Where(t => !existing.Contains(t)).ToList();
            if (missing.Count == 0)
                return new(true, $"Connected to {settings.Server} / {settings.Database}. All 4 Student Reporting tables are present.", []);

            return new(true,
                $"Connected to {settings.Server} / {settings.Database}, but missing table(s): {string.Join(", ", missing)}. Click 'Create missing SR tables' if setting up a new database.",
                missing);
        }
        catch (SqlException ex)
        {
            return new(false, SqlErrors.Plain(ex, settings), []);
        }
        catch (Exception ex)
        {
            return new(false, "Connection failed: " + ex.Message, []);
        }
    }

    public static async Task<string> EnsureStudentReportingTablesAsync(V4SqlSettings settings, string? password = null, CancellationToken ct = default)
    {
        var err = settings.Validate();
        if (err is not null) throw new InvalidOperationException(err);

        await using var conn = new SqlConnection(settings.ConnectionString(password, timeoutSeconds: 20));
        await conn.OpenAsync(ct).ConfigureAwait(false);

        var created = new List<string>();
        foreach (var (name, ddl) in V4SqlSchema.TableDefinitions)
        {
            await using var check = new SqlCommand("SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = @n", conn);
            check.Parameters.AddWithValue("@n", name);
            var exists = Convert.ToInt32(await check.ExecuteScalarAsync(ct).ConfigureAwait(false)) > 0;
            if (!exists)
            {
                await using var create = new SqlCommand(ddl, conn);
                await create.ExecuteNonQueryAsync(ct).ConfigureAwait(false);
                created.Add(name);
            }
        }

        await using (var idx = new SqlCommand(V4SqlSchema.SrFilesFolderIndexSql, conn))
            await idx.ExecuteNonQueryAsync(ct).ConfigureAwait(false);

        return created.Count == 0
            ? $"All Student Reporting tables already exist in {settings.Database}."
            : $"Created missing table(s) in {settings.Database}: {string.Join(", ", created)}.";
    }
}
