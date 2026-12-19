namespace VUSR.SharePoint.Core;

/// <summary>
/// Chooses a reachable folder for Authority to Sit PDFs and bounds every I/O wait
/// so a disconnected network drive cannot freeze the UI.
/// </summary>
public static class LeaOutputPaths
{
    public static readonly TimeSpan ReachabilityTimeout = TimeSpan.FromSeconds(8);
    public static readonly TimeSpan FillTimeout = TimeSpan.FromSeconds(45);
    public static readonly TimeSpan SignatureLoadTimeout = TimeSpan.FromSeconds(15);
    public static readonly TimeSpan OverallTimeout = TimeSpan.FromSeconds(60);

    public static string LocalDirectory => AppPaths.DefaultLeaDirectory;

    /// <summary>3.0.0 I: the organisation's default folder from the installer presets (VU: the P: drive LEA folder). Null in the generic install.</summary>
    public static string? PresetPath { get; set; }
    public const string UsePresetLabel = "Use default folder";

    /// <summary>3.0.0 I: the folder Authority to Sit letters save to. A saved path is used as it is (the P: drive path included).
    /// Blank means the organisation default, else the local AppData folder.</summary>
    public static string ConfiguredOrDefault(string? configuredPath) =>
        string.IsNullOrWhiteSpace(configuredPath) ? (string.IsNullOrWhiteSpace(PresetPath) ? LocalDirectory : PresetPath.Trim()) : configuredPath.Trim();

    static string Bare(string p) => p.Trim().TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
    public static bool SamePath(string? a, string? b) => !string.IsNullOrWhiteSpace(a) && !string.IsNullOrWhiteSpace(b) && string.Equals(Bare(a), Bare(b), StringComparison.OrdinalIgnoreCase);

    /// <summary>A network folder: a UNC path, or the organisation's preset folder (a mapped drive such as P:).</summary>
    public static bool IsDefaultNetworkPath(string? path)
    {
        if (string.IsNullOrWhiteSpace(path)) return false;
        var trimmed = path.Trim();
        if (trimmed.StartsWith(@"\\", StringComparison.Ordinal) || trimmed.StartsWith("//", StringComparison.Ordinal))
            return true;
        return SamePath(trimmed, PresetPath);
    }

    /// <summary>3.0.0 I: the message when the folder could not be used, naming both folders.</summary>
    public static string FallbackText(string wanted, string used) =>
        $"The LEA folder {wanted} could not be reached in time. It may be a network drive that is missing, disconnected or slow. The letter was saved in {used} instead, so nothing was lost. It will be moved to the LEA folder automatically when the folder can be reached. You can change the folder in Settings.";

    /// <summary>
    /// Offline test mode always uses the local AppData folder unless the teacher has set a
    /// different, reachable path. A disconnected default P: drive falls back to local too.
    /// </summary>
    public static async Task<LeaOutputResolution> ResolveAsync(
        string? configuredPath,
        bool offlineTestMode,
        TimeSpan? reachabilityTimeout = null,
        CancellationToken cancellationToken = default)
    {
        var timeout = reachabilityTimeout ?? ReachabilityTimeout;
        var configured = ConfiguredOrDefault(configuredPath);

        if (offlineTestMode && IsDefaultNetworkPath(configured))
        {
            await EnsureDirectoryAsync(LocalDirectory, timeout, cancellationToken).ConfigureAwait(false);
            return new LeaOutputResolution(
                LocalDirectory,
                UsedFallback: true,
                "Offline test mode saves Authority to Sit letters in the local LEA folder under %APPDATA%\\VUSR-SharePoint.");
        }

        if (await TryEnsureDirectoryAsync(configured, timeout, cancellationToken).ConfigureAwait(false))
            return new LeaOutputResolution(configured, UsedFallback: false, "");

        await EnsureDirectoryAsync(LocalDirectory, timeout, cancellationToken).ConfigureAwait(false);
        return new LeaOutputResolution(LocalDirectory, UsedFallback: true, FallbackText(configured, LocalDirectory));
    }

    /// <summary>3.0.0 I: where a letter is saved. The saved folder (or the organisation default) is honoured. Offline test mode keeps a
    /// network folder local. A folder that can't be reached in time falls back to AppData with <see cref="FallbackText"/>.</summary>
    public static Task<LeaOutputResolution> ResolveForLetterAsync(AppSettings settings, CancellationToken cancellationToken = default, TimeSpan? reachabilityTimeout = null) =>
        ResolveAsync(settings.LeaOutputPath, settings.OfflineTestMode, reachabilityTimeout, cancellationToken);

    public static async Task EnsureDirectoryAsync(string path, TimeSpan timeout, CancellationToken cancellationToken)
    {
        if (!await TryEnsureDirectoryAsync(path, timeout, cancellationToken).ConfigureAwait(false))
            throw new TimeoutException("The folder '" + path + "' could not be created or written to in time.");
    }

    public static async Task<bool> TryEnsureDirectoryAsync(string path, TimeSpan timeout, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(path)) return false;
        try
        {
            await RunWithTimeoutAsync(() =>
            {
                Directory.CreateDirectory(path);
                var archive = Path.Combine(path, "ARCHIVE");
                Directory.CreateDirectory(archive);
                var probe = Path.Combine(path, ".vusr-lea-probe");
                File.WriteAllText(probe, "ok");
                try { File.Delete(probe); } catch { /* ignore */ }
                return true;
            }, timeout, "LEA folder check", cancellationToken).ConfigureAwait(false);
            return true;
        }
        catch
        {
            return false;
        }
    }

    public static async Task<T> RunWithTimeoutAsync<T>(
        Func<T> work,
        TimeSpan timeout,
        string what,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(work);
        return await RunWithTimeoutAsync(() => Task.Run(work, CancellationToken.None), timeout, what, cancellationToken)
            .ConfigureAwait(false);
    }

    public static async Task<T> RunWithTimeoutAsync<T>(
        Func<Task<T>> work,
        TimeSpan timeout,
        string what,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(work);
        using var linked = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        linked.CancelAfter(timeout);
        var task = work();
        var delay = Task.Delay(timeout, linked.Token);
        var finished = await Task.WhenAny(task, delay).ConfigureAwait(false);
        if (finished != task)
        {
            LeaLog.Write(what + " timed out after " + ((int)timeout.TotalSeconds) + " seconds.");
            throw new TimeoutException(what + " timed out after " + ((int)timeout.TotalSeconds) + " seconds.");
        }

        return await task.ConfigureAwait(false);
    }
}

public sealed record LeaOutputResolution(string Path, bool UsedFallback, string Reason);
