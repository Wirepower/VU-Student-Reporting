using System.Security.Cryptography;
using System.Text.Json;

namespace VUSR.SharePoint.Core;

/// <summary>3.0.0 I and AQ: one letter saved to the AppData fallback, waiting to go to the LEA folder set in Settings.</summary>
public sealed record LeaMoveItem(string LocalPath, string TargetFolder, string Sha256, long Size, DateTimeOffset QueuedUtc, string StudentId = "");

public sealed record LeaMoved(string From, string To, string Note);

public sealed record LeaMoveReport(IReadOnlyList<LeaMoved> Moved, IReadOnlyList<LeaMoveItem> Waiting, IReadOnlyList<string> Problems, string WaitingFor = "")
{
    public bool Any => Moved.Count > 0;
    public string Text()
    {
        var lines = new List<string>();
        if (Moved.Count > 0)
        {
            lines.Add(Moved.Count == 1 ? "1 Authority to Sit letter saved on this PC while the LEA folder was not available has been moved to the LEA folder:" : $"{Moved.Count} Authority to Sit letters saved on this PC while the LEA folder was not available have been moved to the LEA folder:");
            lines.AddRange(Moved.Select(m => "  " + m.To + (m.Note.Length > 0 ? " (" + m.Note + ")" : "")));
        }
        if (Waiting.Count > 0)
        {
            lines.Add("");
            lines.Add($"Still waiting for the LEA folder {WaitingFor} ({Waiting.Count}):");
            lines.AddRange(Waiting.Select(w => "  " + w.LocalPath));
        }
        return string.Join(Environment.NewLine, lines).Trim();
    }
}

/// <summary>3.0.0 I and AQ (Frank, 21 Nov 2026 7:30pm): every letter saved to the AppData fallback because the LEA folder set in Settings
/// (VU default: the P: drive) could not be reached is queued, and moved there automatically once it can be. Checked in the background at startup and every few
/// minutes, with the existing timeouts, never on the screen thread. The copy is checked (size and SHA-256) before the AppData file is
/// removed and the item leaves the queue. A different file with the same name in the LEA folder is never overwritten blindly: the newer one is kept
/// and the older one goes into the folder's ARCHIVE, so nothing is lost. The queue is a small JSON file beside the AppData letters.</summary>
public sealed class LeaMoveQueue
{
    public static readonly TimeSpan Interval = TimeSpan.FromMinutes(5);
    public static string DefaultFile => Path.Combine(LeaOutputPaths.LocalDirectory, "move-queue.json");

    readonly string _file;
    static readonly object Gate = new();
    static readonly JsonSerializerOptions Json = new() { WriteIndented = true };

    public LeaMoveQueue(string? file = null) => _file = file ?? DefaultFile;

    public IReadOnlyList<LeaMoveItem> Items()
    {
        lock (Gate)
        {
            try { return File.Exists(_file) ? JsonSerializer.Deserialize<List<LeaMoveItem>>(File.ReadAllText(_file)) ?? [] : []; }
            catch (Exception ex) { LeaLog.Write("LEA move queue could not be read: " + ex.GetType().Name); return []; }
        }
    }

    void Save(IReadOnlyList<LeaMoveItem> items)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(_file)!);
        var temp = _file + ".tmp";
        File.WriteAllText(temp, JsonSerializer.Serialize(items, Json));
        File.Move(temp, _file, overwrite: true);
    }

    public static string Hash(string path)
    {
        using var s = File.OpenRead(path);
        return Convert.ToHexString(SHA256.HashData(s));
    }

    /// <summary>The LEA folder setting changed: every waiting letter now goes to the new folder.</summary>
    public void Retarget(string folder)
    {
        if (string.IsNullOrWhiteSpace(folder)) return;
        lock (Gate)
        {
            var items = Items();
            if (items.Count == 0) return;
            Save(items.Select(i => i with { TargetFolder = folder.Trim() }).ToList());
        }
    }

    /// <summary>Queues a letter saved in AppData for the LEA folder. A later save of the same file replaces its entry.</summary>
    public void Enqueue(string localPath, string targetFolder, string studentId = "")
    {
        if (string.IsNullOrWhiteSpace(localPath) || string.IsNullOrWhiteSpace(targetFolder) || LeaOutputPaths.SamePath(Path.GetDirectoryName(localPath), targetFolder)) return;
        lock (Gate)
        {
            var items = Items().Where(i => !string.Equals(i.LocalPath, localPath, StringComparison.OrdinalIgnoreCase)).ToList();
            var info = new FileInfo(localPath);
            items.Add(new LeaMoveItem(localPath, targetFolder.Trim(), Hash(localPath), info.Length, DateTimeOffset.UtcNow, StudentId.Normalize(studentId)));
            Save(items);
        }
        LeaLog.Write("LEA letter queued for the LEA folder.");
    }

    /// <summary>Queues a letter when it went to the AppData fallback instead of a network LEA folder. Offline test mode keeps letters local on purpose.</summary>
    public static void QueueIfFallback(LeaOutputResolution resolved, AppSettings settings, string path, string studentId = "", LeaMoveQueue? queue = null)
    {
        if (!resolved.UsedFallback || settings.OfflineTestMode) return;
        var wanted = LeaOutputPaths.ConfiguredOrDefault(settings.LeaOutputPath);
        if (LeaOutputPaths.SamePath(wanted, LeaOutputPaths.LocalDirectory)) return;
        try { (queue ?? new LeaMoveQueue()).Enqueue(path, wanted, studentId); }
        catch (Exception ex) { LeaLog.Write("LEA letter could not be queued: " + ex.GetType().Name); }
    }

    /// <summary>Tries to move every queued letter. Each folder is checked once with the reachability timeout. Never throws.
    /// <paramref name="moved"/> is called for each moved letter (the Hub updates the ATS record path).</summary>
    /// <param name="currentFolder">The LEA folder set in Settings now. When the setting has changed since a letter was queued, it goes to
    /// the new folder. Null keeps the folder recorded when it was queued.</param>
    public async Task<LeaMoveReport> ProcessAsync(string? currentFolder, Func<string, string, Task>? moved = null, TimeSpan? timeout = null, CancellationToken ct = default)
    {
        var wait = timeout ?? LeaOutputPaths.ReachabilityTimeout;
        var done = new List<LeaMoved>();
        var problems = new List<string>();
        var items = Items();
        var reachable = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        foreach (var queued in items)
        {
            if (ct.IsCancellationRequested) break;
            var item = string.IsNullOrWhiteSpace(currentFolder) ? queued : queued with { TargetFolder = currentFolder.Trim() };
            if (LeaOutputPaths.SamePath(Path.GetDirectoryName(item.LocalPath), item.TargetFolder)) { Remove(item); continue; }
            if (!File.Exists(item.LocalPath)) { Remove(item); problems.Add("Not found any more, removed from the queue: " + item.LocalPath); continue; }
            if (!reachable.TryGetValue(item.TargetFolder, out var ok))
                reachable[item.TargetFolder] = ok = await LeaOutputPaths.TryEnsureDirectoryAsync(item.TargetFolder, wait, ct).ConfigureAwait(false);
            if (!ok) continue;
            try
            {
                var result = await LeaOutputPaths.RunWithTimeoutAsync(() => MoveOne(item), wait + wait, "LEA letter move", ct).ConfigureAwait(false);
                Remove(item);
                done.Add(result);
                if (moved is not null)
                    try { await moved(item.LocalPath, result.To).ConfigureAwait(false); } catch (Exception ex) { LeaLog.Write("ATS record path update failed: " + ex.GetType().Name); }
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                reachable[item.TargetFolder] = false;
                problems.Add(Path.GetFileName(item.LocalPath) + ": " + LeaLog.Sanitize(ex.Message));
                LeaLog.Write("LEA letter move failed, kept in the queue: " + ex.GetType().Name);
            }
        }
        var waiting = Items();
        return new LeaMoveReport(done, waiting, problems, string.IsNullOrWhiteSpace(currentFolder) ? waiting.FirstOrDefault()?.TargetFolder ?? "" : currentFolder.Trim());
    }

    void Remove(LeaMoveItem item)
    {
        lock (Gate) Save(Items().Where(i => !string.Equals(i.LocalPath, item.LocalPath, StringComparison.OrdinalIgnoreCase)).ToList());
    }

    static string ArchiveName(string folder, string fileName, string why) =>
        Path.Combine(folder, "ARCHIVE", Path.GetFileNameWithoutExtension(fileName) + "_" + why + "_" + DateTime.Now.ToString("yyyyMMddHHmmssfff") + ".pdf");

    /// <summary>Copies one letter, checks the copy, then removes the AppData file. Same name in the LEA folder with different content: the newer
    /// stays as the letter, the older goes to ARCHIVE (logged). Throws (item stays queued) if anything can't be checked.</summary>
    static LeaMoved MoveOne(LeaMoveItem item)
    {
        var name = Path.GetFileName(item.LocalPath);
        var target = Path.Combine(item.TargetFolder, name);
        var localHash = Hash(item.LocalPath);
        var note = "";
        Directory.CreateDirectory(Path.Combine(item.TargetFolder, "ARCHIVE"));
        if (File.Exists(target))
        {
            if (string.Equals(Hash(target), localHash, StringComparison.OrdinalIgnoreCase))
            {
                File.Delete(item.LocalPath);
                return new LeaMoved(item.LocalPath, target, "already there");
            }
            if (File.GetLastWriteTimeUtc(target) >= File.GetLastWriteTimeUtc(item.LocalPath))
            {
                // The LEA folder copy is newer: keep it, keep this one in ARCHIVE.
                var keep = ArchiveName(item.TargetFolder, name, "older_copy_from_this_PC");
                CopyChecked(item.LocalPath, keep, localHash);
                File.Delete(item.LocalPath);
                LeaLog.Write("LEA move: a newer letter with the same name was already in the LEA folder. This PC's copy went to ARCHIVE.");
                return new LeaMoved(item.LocalPath, target, "a newer copy was already there, this PC's copy is in ARCHIVE");
            }
            var older = ArchiveName(item.TargetFolder, name, "older");
            File.Copy(target, older, overwrite: false);
            note = "the older copy that was there is in ARCHIVE";
            LeaLog.Write("LEA move: an older letter with the same name was moved to ARCHIVE.");
        }
        CopyChecked(item.LocalPath, target, localHash);
        File.Delete(item.LocalPath);
        return new LeaMoved(item.LocalPath, target, note);
    }

    static void CopyChecked(string from, string to, string hash)
    {
        var temp = to + ".copying";
        File.Copy(from, temp, overwrite: true);
        if (new FileInfo(temp).Length != new FileInfo(from).Length || !string.Equals(Hash(temp), hash, StringComparison.OrdinalIgnoreCase))
        {
            try { File.Delete(temp); } catch { /* ignore */ }
            throw new IOException("The copy of " + Path.GetFileName(from) + " did not match, so the letter stays on this PC and is tried again later.");
        }
        File.Move(temp, to, overwrite: true);
        if (!string.Equals(Hash(to), hash, StringComparison.OrdinalIgnoreCase))
            throw new IOException("The copy of " + Path.GetFileName(from) + " could not be checked, so the letter stays on this PC and is tried again later.");
    }
}
