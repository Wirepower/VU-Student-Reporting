using System.Globalization;

namespace VUSR.SharePoint.Core;

/// <summary>3.0.0 AQ: file access for the letter search, so tests can count calls and simulate a P: drive that is down or slow.</summary>
public interface ILeaFiles
{
    IReadOnlyList<string> Find(string folder, string prefix);
    DateTime LastWrite(string path);
    bool Exists(string path);
}

public sealed class LeaDiskFiles : ILeaFiles
{
    public static LeaDiskFiles Instance { get; } = new();
    public IReadOnlyList<string> Find(string folder, string prefix) =>
        Directory.Exists(folder) ? Directory.EnumerateFiles(folder, prefix + "*.pdf", SearchOption.TopDirectoryOnly).ToList() : [];
    public DateTime LastWrite(string path) => File.GetLastWriteTime(path);
    public bool Exists(string path) => File.Exists(path);
}

/// <summary>3.0.0 AQ: an Authority to Sit letter recorded by the Hub (the ATS record). Path is the full path when known, SharedFolder and
/// FileName point to the shared copy (SharePoint library folder, or the SQL Server copy of it).</summary>
public sealed record AtsLetterRecord(string StudentId, string GivenName, string FamilyName, string Path, string FileName, string SharedFolder,
    string SignedBy, string GeneratedBy, DateTimeOffset? WhenUtc, string Assessment = "");

public enum EarlierLetterSource { Record, SharedCopy, LeaFolder, AppData, Browsed }

public sealed record EarlierLetter(string Path, string FileName, DateTime Date, bool DateFromName, EarlierLetterSource Source, string SignedBy = "")
{
    public string Display => FileName + " (" + Date.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) + ")";
}

public sealed record EarlierLetterResult(IReadOnlyList<EarlierLetter> Letters, AtsLetterRecord? Record, bool LeaFolderUnavailable, string LeaFolder)
{
    public static EarlierLetterResult Empty { get; } = new([], null, false, "");
    public bool Found => Letters.Count > 0 || Record is not null;
    public EarlierLetter? Newest => Letters.FirstOrDefault();

    /// <summary>The note on Student units (and the main page search) for an authorised user.</summary>
    public string Note()
    {
        var parts = new List<string>();
        if (Newest is { } n)
            parts.Add("Earlier Authority to Sit letter found (" + n.Date.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) +
                (Record is { SignedBy.Length: > 0 } r ? ", signed by " + r.SignedBy : "") + ").");
        else if (Record is { } rec)
            parts.Add("Earlier Authority to Sit letter found (" + (rec.WhenUtc?.ToLocalTime().ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) ?? "date not recorded") +
                (rec.SignedBy.Length > 0 ? ", signed by " + rec.SignedBy : "") + "), but its file was not found. Use Browse to existing letter.");
        if (Letters.Count > 1) parts.Add("The newest is selected. Pick another in the Letter list if needed.");
        if (LeaFolderUnavailable) parts.Add(EarlierLetters.LeaFolderDownText(LeaFolder));
        return string.Join(" ", parts);
    }
}

/// <summary>3.0.0 AQ (Frank, 21 Nov 2026): finds an earlier Authority to Sit letter for a student. Authorised users only (an unauthorised
/// user makes no lookup at all, so their load time is unchanged). Order: the ATS record and its shared copy, then the AppData fallback
/// folder, then the LEA folder set in Settings (VU default: the P: drive) with the existing reachability timeout, so a slow or missing P: never holds things up.
/// Files match by the prefix "StudentID_" (LeaPdfGenerator.SuggestedFileName), so a longer ID never matches. Newest by the date in the
/// file name, else the last modified time.</summary>
public static class EarlierLetters
{
    /// <summary>Names the LEA folder set in Settings (the P: drive is only the VU default).</summary>
    public static string LeaFolderDownText(string folder) =>
        "The LEA folder " + folder + " is not available, so it was not searched. Use Browse to existing letter if the letter is there.";

    public static string Prefix(string studentId) => StudentId.Normalize(studentId) + "_";

    public static bool Matches(string fileName, string studentId)
    {
        var id = StudentId.Normalize(studentId);
        return id.Length > 0 && fileName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) && fileName.StartsWith(id + "_", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>The ddMMyyyy date at the end of the file name, or null.</summary>
    public static DateTime? DateFromName(string fileName)
    {
        var stem = System.IO.Path.GetFileNameWithoutExtension(fileName);
        var last = stem.Split('_').LastOrDefault() ?? "";
        return DateTime.TryParseExact(last, "ddMMyyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out var d) ? d : null;
    }

    /// <summary>Given and family name from StudentID_FirstName_Surname_ddMMyyyy.pdf (blank when the name doesn't follow the pattern).</summary>
    public static (string Given, string Family) NameFromFile(string fileName)
    {
        var parts = System.IO.Path.GetFileNameWithoutExtension(fileName).Split('_');
        if (parts.Length < 3) return ("", "");
        var end = DateFromName(fileName) is null ? parts.Length : parts.Length - 1;
        if (end <= 1) return ("", "");
        var given = parts[1];
        var family = end > 2 ? string.Join(" ", parts[2..end]) : "";
        return (given, family);
    }

    public static EarlierLetter Describe(ILeaFiles files, string path, EarlierLetterSource source, string signedBy = "")
    {
        var name = System.IO.Path.GetFileName(path);
        var fromName = DateFromName(name);
        DateTime date;
        if (fromName is { } d) date = d;
        else { try { date = files.LastWrite(path); } catch { date = DateTime.MinValue; } }
        return new EarlierLetter(path, name, date, fromName is not null, source, signedBy);
    }

    /// <summary>Newest first: the date in the name (or last modified), then the last modified time.</summary>
    public static IReadOnlyList<EarlierLetter> Order(IEnumerable<EarlierLetter> letters, ILeaFiles files) =>
        letters.OrderByDescending(l => l.Date).ThenByDescending(l => { try { return files.LastWrite(l.Path); } catch { return DateTime.MinValue; } }).ToList();

    /// <summary>Finds the earlier letters. Returns <see cref="EarlierLetterResult.Empty"/> straight away for an unauthorised user.</summary>
    public static async Task<EarlierLetterResult> FindAsync(
        AtsAuthority authority,
        string studentId,
        Func<string, CancellationToken, Task<IReadOnlyList<AtsLetterRecord>>>? records,
        string? leaFolder,
        string appDataFolder,
        ILeaFiles? files = null,
        TimeSpan? timeout = null,
        CancellationToken ct = default)
    {
        if (!authority.Authorised || string.IsNullOrWhiteSpace(studentId)) return EarlierLetterResult.Empty;
        files ??= LeaDiskFiles.Instance;
        var wait = timeout ?? LeaOutputPaths.ReachabilityTimeout;
        var prefix = Prefix(studentId);
        var found = new List<EarlierLetter>();
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        void Add(EarlierLetter l) { if (names.Add(l.FileName)) found.Add(l); }

        // 1. The ATS record (and its shared copy, which is read when the letter is appended).
        AtsLetterRecord? record = null;
        if (records is not null)
        {
            try
            {
                var list = await LeaOutputPaths.RunWithTimeoutAsync(() => records(studentId, ct), wait, "ATS record lookup", ct).ConfigureAwait(false);
                record = list.Where(r => StudentId.Normalize(r.StudentId) == StudentId.Normalize(studentId)).OrderByDescending(r => r.WhenUtc).FirstOrDefault();
            }
            catch (Exception ex) when (ex is not OperationCanceledException) { LeaLog.Write("ATS record lookup skipped: " + ex.GetType().Name); }
        }

        // 2. The AppData fallback folder (local, quick).
        var local = await SearchAsync(files, appDataFolder, prefix, studentId, EarlierLetterSource.AppData, wait, ct).ConfigureAwait(false);

        // 3. The LEA folder (the P: drive), bounded by the reachability timeout.
        var lea = string.IsNullOrWhiteSpace(leaFolder) || LeaOutputPaths.SamePath(leaFolder, appDataFolder) ? null : leaFolder.Trim();
        var down = false;
        IReadOnlyList<EarlierLetter> onLea = [];
        if (lea is not null)
        {
            try { onLea = await SearchOrThrowAsync(files, lea, prefix, studentId, EarlierLetterSource.LeaFolder, wait, ct).ConfigureAwait(false); }
            catch (Exception ex) when (ex is not OperationCanceledException) { down = true; LeaLog.Write("LEA folder search skipped: " + ex.GetType().Name); }
        }

        // The record's own file first when it can still be found, then the LEA folder copy, then AppData.
        if (record is { } rec)
        {
            var path = rec.Path;
            var onLeaPath = path.Length > 0 && lea is not null && path.StartsWith(lea, StringComparison.OrdinalIgnoreCase);
            if (path.Length > 0 && !(onLeaPath && down))
            {
                bool exists;
                try { exists = await LeaOutputPaths.RunWithTimeoutAsync(() => files.Exists(path), wait, "ATS record file check", ct).ConfigureAwait(false); }
                catch (Exception ex) when (ex is not OperationCanceledException) { exists = false; }
                if (exists) Add(Describe(files, path, EarlierLetterSource.Record, rec.SignedBy));
            }
        }
        foreach (var l in onLea) Add(l);
        foreach (var l in local) Add(l);
        if (record is { FileName.Length: > 0 } sr && sr.SharedFolder.Length > 0 && !names.Contains(sr.FileName))
        {
            var d = DateFromName(sr.FileName) ?? sr.WhenUtc?.LocalDateTime ?? DateTime.MinValue;
            Add(new EarlierLetter(sr.SharedFolder + "/" + sr.FileName, sr.FileName, d, DateFromName(sr.FileName) is not null, EarlierLetterSource.SharedCopy, sr.SignedBy));
        }
        return new EarlierLetterResult(Order(found, files), record, down, lea ?? "");
    }

    static async Task<IReadOnlyList<EarlierLetter>> SearchAsync(ILeaFiles files, string folder, string prefix, string studentId, EarlierLetterSource source, TimeSpan wait, CancellationToken ct)
    {
        try { return await SearchOrThrowAsync(files, folder, prefix, studentId, source, wait, ct).ConfigureAwait(false); }
        catch (Exception ex) when (ex is not OperationCanceledException) { LeaLog.Write("Letter search skipped: " + ex.GetType().Name); return []; }
    }

    static async Task<IReadOnlyList<EarlierLetter>> SearchOrThrowAsync(ILeaFiles files, string folder, string prefix, string studentId, EarlierLetterSource source, TimeSpan wait, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(folder)) return [];
        return await LeaOutputPaths.RunWithTimeoutAsync(() =>
            (IReadOnlyList<EarlierLetter>)files.Find(folder, prefix).Where(p => Matches(System.IO.Path.GetFileName(p), studentId))
                .Select(p => Describe(files, p, source)).ToList(), wait, "Letter search in " + source, ct).ConfigureAwait(false);
    }
}
