using System.Security.Cryptography;
using System.Text;

namespace VUSR.SharePoint.Core;

public enum AccessLevel
{
    NormalTeacher = 0,
    AuthorisedTeacher = 1,
    FullAdmin = 2
}

public sealed record AccessPasswordEntry(
    string Id,
    string Name,
    AccessLevel Level,
    string SaltBase64,
    string HashBase64,
    int Iterations,
    string UpdatedUtc);

public sealed record AccessSession(
    AccessLevel Level,
    string DisplayName,
    bool IsMasterFallback)
{
    public static AccessSession Normal { get; } = new(AccessLevel.NormalTeacher, "", false);

    public static AccessSession MasterFallback() =>
        new(AccessLevel.FullAdmin, "Master Admin", true);

    public bool IsLoggedIn => Level != AccessLevel.NormalTeacher;

    /// <summary>Full Admin only: Settings button and all Settings tabs (SQL, Passwords, Imports, Templates, etc.).</summary>
    public bool CanOpenSettings => Level == AccessLevel.FullAdmin;

    /// <summary>Full Admin only: Passwords &amp; Access management.</summary>
    public bool CanManagePasswords => Level == AccessLevel.FullAdmin;

    /// <summary>Full Admin only: Database imports (strictly inside Settings, never on main page).</summary>
    public bool CanImportDatabase => Level == AccessLevel.FullAdmin;

    /// <summary>Authorised Teacher or Full Admin: tick/untick student units without re-prompting.</summary>
    public bool CanEditStudentUnits => Level is AccessLevel.AuthorisedTeacher or AccessLevel.FullAdmin;

    /// <summary>Authorised Teacher or Full Admin: generate and sign Authority to Sit letters.</summary>
    public bool CanUseAuthorityToSit => Level is AccessLevel.AuthorisedTeacher or AccessLevel.FullAdmin;

    /// <summary>Authorised Teacher or Full Admin: Email Profiling Correspondence.</summary>
    public bool CanEmailProfilingCorrespondence => Level is AccessLevel.AuthorisedTeacher or AccessLevel.FullAdmin;

    /// <summary>Never show a visible Login button on the main page (hidden behind version double-click / Ctrl+Shift+L).</summary>
    public bool ShowLoginButtonOnMainPage => false;

    /// <summary>Never show database update/import controls on the main page.</summary>
    public bool ShowImportsOnMainPage => false;

    /// <summary>Show Log out control only while logged in.</summary>
    public bool ShowLogoutControl => IsLoggedIn;

    public string StatusIndicator => Level switch
    {
        AccessLevel.FullAdmin => $"Admin mode ({DisplayName})",
        AccessLevel.AuthorisedTeacher => $"Authorised ({DisplayName})",
        _ => ""
    };

    /// <summary>
    /// Builds the AtsAuthority used by StudentUnitsForm for unit tick editability,
    /// Authority to Sit letters, and Email Profiling Correspondence.
    /// </summary>
    public AtsAuthority BuildAtsAuthority(IReadOnlyList<AtsSigner>? extraSigners = null)
    {
        if (!CanUseAuthorityToSit)
            return AtsAuthority.None;

        // 19 Dec 2026 (Frank: "Why is there a Master Admin in the Authorized Teacher list"): the signed-in login name is never a signer.
        // The signers are only the teachers ticked Authorised Teacher in Settings > Teachers.
        var me = new AtsSigner("v4:" + DisplayName, DisplayName);
        var signers = new List<AtsSigner>();
        if (extraSigners is not null)
        {
            foreach (var s in extraSigners)
            {
                if (!string.IsNullOrWhiteSpace(s.Name) &&
                    !signers.Any(x => string.Equals(x.Name, s.Name, StringComparison.OrdinalIgnoreCase)))
                {
                    signers.Add(s);
                }
            }
        }

        return new AtsAuthority
        {
            Authorised = true,
            CanPickAny = true,
            Me = me,
            Signers = signers
        };
    }
}

public static class PasswordHasher
{
    public const int DefaultIterations = 150_000;
    public const int SaltBytes = 16;
    public const int HashBytes = 32;

    public static (string SaltBase64, string HashBase64, int Iterations) Hash(string password, int iterations = DefaultIterations)
    {
        if (string.IsNullOrEmpty(password))
            throw new ArgumentException("Password cannot be empty.", nameof(password));
        if (iterations < 10_000)
            throw new ArgumentOutOfRangeException(nameof(iterations), "Iterations must be at least 10,000.");

        var salt = RandomNumberGenerator.GetBytes(SaltBytes);
        var hash = Rfc2898DeriveBytes.Pbkdf2(
            Encoding.UTF8.GetBytes(password),
            salt,
            iterations,
            HashAlgorithmName.SHA256,
            HashBytes);

        return (Convert.ToBase64String(salt), Convert.ToBase64String(hash), iterations);
    }

    public static bool Verify(string? password, string? saltBase64, string? hashBase64, int iterations)
    {
        if (string.IsNullOrEmpty(password) || string.IsNullOrWhiteSpace(saltBase64) || string.IsNullOrWhiteSpace(hashBase64))
            return false;
        if (iterations < 10_000 || iterations > 2_000_000)
            return false;

        try
        {
            var salt = Convert.FromBase64String(saltBase64);
            var expected = Convert.FromBase64String(hashBase64);
            var actual = Rfc2898DeriveBytes.Pbkdf2(
                Encoding.UTF8.GetBytes(password),
                salt,
                iterations,
                HashAlgorithmName.SHA256,
                expected.Length);
            return CryptographicOperations.FixedTimeEquals(actual, expected);
        }
        catch
        {
            return false;
        }
    }

    public static bool ConstantTimeEquals(string? a, string? b)
    {
        if (string.IsNullOrEmpty(a) || string.IsNullOrEmpty(b)) return false;
        var ba = Encoding.UTF8.GetBytes(a);
        var bb = Encoding.UTF8.GetBytes(b);
        return ba.Length == bb.Length && CryptographicOperations.FixedTimeEquals(ba, bb);
    }
}

/// <summary>
/// Manages multiple named hashed passwords stored in ElectrotechnologyHUB (SAR_AccessPasswords via ISiteStore),
/// with V3.2's existing Settings password kept as the built-in Full Admin master fallback so Frank is never locked out.
/// </summary>
public static class AccessPasswordStore
{
    public const string ListTitle = "SAR_AccessPasswords";
    public const int MinPasswordLength = 4;

    public static async Task EnsureListAsync(ISiteStore store, CancellationToken ct = default)
    {
        var existing = await store.GetListAsync(ListTitle, ct).ConfigureAwait(false);
        if (existing is not null) return;
        await store.CreateListAsync(new ListDefinition(
            ListTitle,
            "Standalone V4 access passwords (PBKDF2-SHA256 hashes)",
            [
                new ColumnDefinition("AccessLevel", ColumnType.Text),
                new ColumnDefinition("PasswordSalt", ColumnType.Text),
                new ColumnDefinition("PasswordHash", ColumnType.Text),
                new ColumnDefinition("Iterations", ColumnType.Number),
                new ColumnDefinition("UpdatedUtc", ColumnType.Text)
            ]), ct).ConfigureAwait(false);
    }

    public static async Task<IReadOnlyList<AccessPasswordEntry>> LoadAsync(ISiteStore store, CancellationToken ct = default)
    {
        var list = await store.GetListAsync(ListTitle, ct).ConfigureAwait(false);
        if (list is null) return [];

        var rows = await store.GetItemsAsync(ListTitle, ct).ConfigureAwait(false);
        var result = new List<AccessPasswordEntry>();
        foreach (var r in rows)
        {
            var id = Text(r, "id");
            var name = Text(r, "Title");
            var levelText = Text(r, "AccessLevel");
            var salt = Text(r, "PasswordSalt");
            var hash = Text(r, "PasswordHash");
            var iter = int.TryParse(Text(r, "Iterations"), out var parsed) ? parsed : PasswordHasher.DefaultIterations;
            var updated = Text(r, "UpdatedUtc");

            if (string.IsNullOrWhiteSpace(id) || string.IsNullOrWhiteSpace(name) || string.IsNullOrWhiteSpace(hash))
                continue;

            var level = ParseLevel(levelText);
            if (level == AccessLevel.NormalTeacher) continue;

            result.Add(new AccessPasswordEntry(id, name, level, salt, hash, iter, updated));
        }

        return result.OrderBy(e => e.Name, StringComparer.OrdinalIgnoreCase).ToList();
    }

    public static async Task<AccessPasswordEntry> AddAsync(
        ISiteStore store,
        string name,
        AccessLevel level,
        string plainPassword,
        CancellationToken ct = default)
    {
        ValidateInputs(name, level, plainPassword, requirePassword: true);
        await EnsureListAsync(store, ct).ConfigureAwait(false);

        var (salt, hash, iter) = PasswordHasher.Hash(plainPassword);
        var now = DateTimeOffset.UtcNow.ToString("O");
        await store.AddItemsAsync(ListTitle,
        [
            new Dictionary<string, object?>
            {
                ["Title"] = name.Trim(),
                ["AccessLevel"] = FormatLevel(level),
                ["PasswordSalt"] = salt,
                ["PasswordHash"] = hash,
                ["Iterations"] = iter,
                ["UpdatedUtc"] = now
            }
        ], ct).ConfigureAwait(false);

        var all = await LoadAsync(store, ct).ConfigureAwait(false);
        return all.Last(e => string.Equals(e.Name, name.Trim(), StringComparison.OrdinalIgnoreCase) && e.HashBase64 == hash);
    }

    public static async Task UpdateAsync(
        ISiteStore store,
        string id,
        string name,
        AccessLevel level,
        string? newPlainPassword = null,
        CancellationToken ct = default)
    {
        if (string.IsNullOrWhiteSpace(id))
            throw new ArgumentException("Entry ID is required.", nameof(id));
        ValidateInputs(name, level, newPlainPassword, requirePassword: false);

        var fields = new Dictionary<string, object?>
        {
            ["Title"] = name.Trim(),
            ["AccessLevel"] = FormatLevel(level),
            ["UpdatedUtc"] = DateTimeOffset.UtcNow.ToString("O")
        };

        if (!string.IsNullOrEmpty(newPlainPassword))
        {
            var (salt, hash, iter) = PasswordHasher.Hash(newPlainPassword);
            fields["PasswordSalt"] = salt;
            fields["PasswordHash"] = hash;
            fields["Iterations"] = iter;
        }

        await store.UpdateItemFieldsAsync(ListTitle, id, fields, ct).ConfigureAwait(false);
    }

    public static async Task DeleteAsync(ISiteStore store, string id, CancellationToken ct = default)
    {
        if (string.IsNullOrWhiteSpace(id))
            throw new ArgumentException("Entry ID is required.", nameof(id));
        await store.DeleteItemsAsync(ListTitle, [id], ct).ConfigureAwait(false);
    }

    /// <summary>
    /// Authenticates a password against stored PBKDF2 entries in SAR_AccessPasswords first,
    /// then falls back to the built-in V3.2 Settings password as Full Admin.
    /// If SQL is not yet connected or reachable, the built-in master fallback still works so Frank can open Settings.
    /// </summary>
    public static async Task<AccessSession?> AuthenticateAsync(
        ISiteStore? store,
        string? plainPassword,
        Func<string?>? masterFallbackProvider = null,
        CancellationToken ct = default)
    {
        if (string.IsNullOrEmpty(plainPassword))
            return null;

        if (store is not null)
        {
            try
            {
                var entries = await LoadAsync(store, ct).ConfigureAwait(false);
                foreach (var entry in entries)
                {
                    if (PasswordHasher.Verify(plainPassword, entry.SaltBase64, entry.HashBase64, entry.Iterations))
                        return new AccessSession(entry.Level, entry.Name, false);
                }
            }
            catch
            {
                // SQL may not be connected yet on first launch; allow master fallback to unlock Settings.
            }
        }

        var fallback = masterFallbackProvider is not null
            ? masterFallbackProvider()
            : AdminEmbeddedPasswords.SettingsDefault;

        if (!string.IsNullOrEmpty(fallback) && PasswordHasher.ConstantTimeEquals(plainPassword, fallback))
            return AccessSession.MasterFallback();

        return null;
    }

    public static string FormatLevel(AccessLevel level) => level switch
    {
        AccessLevel.FullAdmin => "FullAdmin",
        AccessLevel.AuthorisedTeacher => "AuthorisedTeacher",
        _ => "NormalTeacher"
    };

    public static string FriendlyLevel(AccessLevel level) => level switch
    {
        AccessLevel.FullAdmin => "Full Admin",
        AccessLevel.AuthorisedTeacher => "Authorised Teacher",
        _ => "Normal Teacher"
    };

    public static AccessLevel ParseLevel(string? text) => (text ?? "").Trim().ToLowerInvariant() switch
    {
        "fulladmin" or "full admin" or "admin" => AccessLevel.FullAdmin,
        "authorisedteacher" or "authorised teacher" or "authorized teacher" or "teacher" => AccessLevel.AuthorisedTeacher,
        _ => AccessLevel.NormalTeacher
    };

    private static void ValidateInputs(string name, AccessLevel level, string? password, bool requirePassword)
    {
        if (string.IsNullOrWhiteSpace(name))
            throw new ArgumentException("A display name is required.", nameof(name));
        if (level is not (AccessLevel.FullAdmin or AccessLevel.AuthorisedTeacher))
            throw new ArgumentException("Access level must be Full Admin or Authorised Teacher.", nameof(level));
        if (requirePassword && string.IsNullOrEmpty(password))
            throw new ArgumentException("A password is required.", nameof(password));
        if (!string.IsNullOrEmpty(password) && password.Length < MinPasswordLength)
            throw new ArgumentException($"Password must be at least {MinPasswordLength} characters.", nameof(password));
    }

    private static string Text(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var val) ? val?.ToString()?.Trim() ?? "" : "";
}
