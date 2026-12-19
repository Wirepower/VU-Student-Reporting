using System.Globalization;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace VUSR.SharePoint.Core;

/// <summary>19 Dec 2026: Check for Updates for VU Student Reporting V4, using the same mechanism as V3.2 (UpdateModule.vb):
/// GET https://api.github.com/repos/Wirepower/VU-Student-Reporting/releases/latest, the same request headers, the same release-notes
/// keys (min_required_tag, force_update, asset_name) and the same asset order (.msi, .msixbundle, .msix, .exe, .zip).
/// Difference from V3.2: an update is offered only when the release version is strictly newer (remote &gt; current), so V4 4.0.0 is
/// never offered the older V3.2 release (V3.2 also offered an update when the numbers matched but the tag text differed).</summary>
public sealed class GitHubUpdateChecker
{
    public const string GitHubOwner = "Wirepower";
    public const string GitHubRepo = "VU-Student-Reporting";
    public const string LatestReleaseUrl = "https://api.github.com/repos/" + GitHubOwner + "/" + GitHubRepo + "/releases/latest";
    public const string ReleasesPageUrl = "https://github.com/" + GitHubOwner + "/" + GitHubRepo + "/releases";
    /// <summary>Same User-Agent as V3.2 (GitHub rejects requests without one).</summary>
    public const string UserAgentProduct = "StudentAttendanceReporting";
    public const string UserAgentVersion = "1.0";
    public static readonly TimeSpan CheckTimeout = TimeSpan.FromSeconds(20);
    public static readonly TimeSpan DownloadTimeout = TimeSpan.FromMinutes(30);
    static readonly string[] ExtensionPriority = { ".msi", ".msixbundle", ".msix", ".exe", ".zip" };

    readonly HttpMessageHandler? _handler;

    /// <param name="handler">Optional handler (tests). Null uses the normal network handler.</param>
    public GitHubUpdateChecker(HttpMessageHandler? handler = null) => _handler = handler;

    HttpClient CreateClient(TimeSpan timeout)
    {
        var client = _handler is null ? new HttpClient() : new HttpClient(_handler, disposeHandler: false);
        client.Timeout = timeout;
        client.DefaultRequestHeaders.UserAgent.Add(new ProductInfoHeaderValue(UserAgentProduct, UserAgentVersion));
        return client;
    }

    /// <summary>Checks GitHub for the latest release. Never throws: network, firewall, proxy and offline failures come back as
    /// <see cref="UpdateCheckResult.IsSuccessful"/> = false with a plain-English message.</summary>
    public async Task<UpdateCheckResult> CheckAsync(string currentVersion, CancellationToken ct = default)
    {
        try
        {
            using var client = CreateClient(CheckTimeout);
            client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.github+json"));
            using var response = await client.GetAsync(LatestReleaseUrl, ct).ConfigureAwait(false);
            if (response.StatusCode == HttpStatusCode.NotFound)
                return UpdateCheckResult.Failed(currentVersion, "No releases were found on GitHub.");
            if (!response.IsSuccessStatusCode)
                return UpdateCheckResult.Failed(currentVersion,
                    $"GitHub check failed ({(int)response.StatusCode} {response.ReasonPhrase}).");
            var json = await response.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
            return Evaluate(json, currentVersion);
        }
        catch (OperationCanceledException) when (!ct.IsCancellationRequested)
        {
            return UpdateCheckResult.Failed(currentVersion, "GitHub did not answer in time. Check the internet connection or VU VPN / proxy.");
        }
        catch (OperationCanceledException)
        {
            return UpdateCheckResult.Failed(currentVersion, "The update check was cancelled.");
        }
        catch (Exception ex)
        {
            return UpdateCheckResult.Failed(currentVersion, "Could not reach GitHub. Check the internet connection or VU VPN / proxy. (" + Innermost(ex).Message + ")");
        }
    }

    /// <summary>Reads a GitHub "releases/latest" JSON reply and decides whether it is newer than <paramref name="currentVersion"/>.</summary>
    public static UpdateCheckResult Evaluate(string json, string currentVersion)
    {
        try
        {
            using var doc = JsonDocument.Parse(json);
            var root = doc.RootElement;
            if (root.ValueKind != JsonValueKind.Object)
                return UpdateCheckResult.Failed(currentVersion, "GitHub returned an unexpected reply.");

            var release = new UpdateReleaseInfo
            {
                TagName = GetString(root, "tag_name"),
                Name = GetString(root, "name"),
                HtmlUrl = GetString(root, "html_url"),
                Body = GetString(root, "body"),
                Assets = ParseAssets(root)
            };
            if (DateTime.TryParse(GetString(root, "published_at"), CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal, out var published))
                release.PublishedAt = published;

            if (TryParseVersion(release.TagName) is null)
                return UpdateCheckResult.Failed(currentVersion, $"The latest GitHub release ({release.TagName}) has no version number.");

            var policy = ParsePolicy(release.Body);
            var updateAvailable = IsNewer(currentVersion, release.TagName);
            var mandatory = IsMandatory(currentVersion, release.TagName, updateAvailable, policy);
            return new UpdateCheckResult
            {
                IsSuccessful = true,
                CurrentVersion = currentVersion,
                LatestRelease = release,
                IsUpdateAvailable = updateAvailable,
                IsMandatory = mandatory,
                MandatoryReason = MandatoryReason(mandatory, currentVersion, release.TagName, policy),
                PreferredAsset = SelectPreferredAsset(release.Assets, policy.PreferredAssetName, release.TagName)
            };
        }
        catch (JsonException)
        {
            return UpdateCheckResult.Failed(currentVersion, "GitHub returned an unexpected reply.");
        }
    }

    /// <summary>Downloads the chosen installer to %TEMP%\VUStudentReporting-V4\updates\&lt;tag&gt;\ (re-using a complete earlier download,
    /// as V3.2 does). Never throws.</summary>
    public async Task<UpdateDownloadResult> DownloadAsync(UpdateCheckResult check, string? tempRoot = null,
        IProgress<int>? progress = null, CancellationToken ct = default)
    {
        var asset = check.PreferredAsset;
        if (asset is null)
            return UpdateDownloadResult.Failed("No installer is attached to this release.");
        if (string.IsNullOrWhiteSpace(asset.DownloadUrl))
            return UpdateDownloadResult.Failed("Release asset URL is missing.");
        try
        {
            var name = Path.GetFileName(asset.Name);
            if (string.IsNullOrWhiteSpace(name)) name = "VU-Student-Reporting-V4-update.bin";
            var folder = Path.Combine(tempRoot ?? Path.GetTempPath(), "VUStudentReporting-V4", "updates", SafePathPart(check.LatestRelease?.TagName));
            Directory.CreateDirectory(folder);
            var target = Path.Combine(folder, name);

            if (File.Exists(target) && asset.SizeBytes > 0 && new FileInfo(target).Length == asset.SizeBytes)
            {
                progress?.Report(100);
                return new UpdateDownloadResult { IsSuccessful = true, DownloadedFilePath = target };
            }

            using var client = CreateClient(DownloadTimeout);
            client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/octet-stream"));
            using var response = await client.GetAsync(asset.DownloadUrl, HttpCompletionOption.ResponseHeadersRead, ct).ConfigureAwait(false);
            response.EnsureSuccessStatusCode();
            var total = response.Content.Headers.ContentLength ?? asset.SizeBytes;
            var partial = target + ".part";
            await using (var source = await response.Content.ReadAsStreamAsync(ct).ConfigureAwait(false))
            await using (var dest = new FileStream(partial, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                var buffer = new byte[81920];
                long done = 0;
                int read;
                while ((read = await source.ReadAsync(buffer, ct).ConfigureAwait(false)) > 0)
                {
                    await dest.WriteAsync(buffer.AsMemory(0, read), ct).ConfigureAwait(false);
                    done += read;
                    if (total > 0) progress?.Report((int)Math.Min(99, done * 100 / total));
                }
            }
            if (asset.SizeBytes > 0 && new FileInfo(partial).Length != asset.SizeBytes)
            {
                File.Delete(partial);
                return UpdateDownloadResult.Failed("The download was incomplete. Please try again.");
            }
            File.Move(partial, target, overwrite: true);
            progress?.Report(100);
            return new UpdateDownloadResult { IsSuccessful = true, DownloadedFilePath = target };
        }
        catch (OperationCanceledException)
        {
            return UpdateDownloadResult.Failed("The download was cancelled or timed out.");
        }
        catch (Exception ex)
        {
            return UpdateDownloadResult.Failed(Innermost(ex).Message);
        }
    }

    // ---------- version comparison ----------

    /// <summary>The first number sequence in a tag, e.g. "v4.1.0" -&gt; 4.1.0, "v3.2sql" -&gt; 3.2, "V3.1" -&gt; 3.1. Missing parts are 0.</summary>
    public static Version? TryParseVersion(string? tag)
    {
        if (string.IsNullOrWhiteSpace(tag)) return null;
        var m = Regex.Match(tag, @"(\d+(?:\.\d+)*)");
        if (!m.Success) return null;
        var parts = m.Groups[1].Value.Split('.')
            .Select(p => int.TryParse(p, NumberStyles.None, CultureInfo.InvariantCulture, out var n) ? n : (int?)null)
            .Where(n => n is not null).Select(n => n!.Value).Take(4).ToList();
        if (parts.Count == 0) return null;
        while (parts.Count < 4) parts.Add(0);
        return new Version(parts[0], parts[1], parts[2], parts[3]);
    }

    /// <summary>True only when the latest release version is strictly greater than the current version.</summary>
    public static bool IsNewer(string? currentVersion, string? latestTag)
    {
        var current = TryParseVersion(currentVersion);
        var latest = TryParseVersion(latestTag);
        if (current is null || latest is null) return false;
        return latest > current;
    }

    // ---------- release notes policy (same keys as V3.2) ----------

    internal sealed class Policy
    {
        public string? MinRequiredTag;
        public bool ForceUpdate;
        public string? PreferredAssetName;
    }

    internal static Policy ParsePolicy(string? body)
    {
        var policy = new Policy();
        if (string.IsNullOrWhiteSpace(body)) return policy;
        foreach (var raw in body.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
        {
            var line = raw.Trim();
            if (line.Length == 0 || line.StartsWith('#') || line.StartsWith("//")) continue;
            var sep = line.IndexOf('=');
            if (sep < 0) sep = line.IndexOf(':');
            if (sep <= 0) continue;
            var key = line[..sep].Trim().ToLowerInvariant();
            var value = line[(sep + 1)..].Trim();
            switch (key)
            {
                case "min_required_tag" or "min-required-tag" or "minimum_required_tag":
                    policy.MinRequiredTag = value; break;
                case "force_update" or "force-update" or "mandatory_update" or "mandatory-update":
                    policy.ForceUpdate = value.ToLowerInvariant() is "true" or "1" or "yes" or "y"; break;
                case "asset_name" or "asset-name" or "preferred_asset":
                    policy.PreferredAssetName = value; break;
            }
        }
        return policy;
    }

    static bool IsMandatory(string current, string latest, bool updateAvailable, Policy policy)
    {
        if (!string.IsNullOrWhiteSpace(policy.MinRequiredTag))
        {
            var min = TryParseVersion(policy.MinRequiredTag);
            var cur = TryParseVersion(current);
            // Strict: only when this version is below the minimum (V3.2 also forced it when the minimum tag could not be read).
            if (min is not null && cur is not null && cur < min) return true;
        }
        return policy.ForceUpdate && updateAvailable;
    }

    static string MandatoryReason(bool mandatory, string current, string latest, Policy policy)
    {
        if (!mandatory) return "";
        if (!string.IsNullOrWhiteSpace(policy.MinRequiredTag) && TryParseVersion(policy.MinRequiredTag) is { } min
            && TryParseVersion(current) is { } cur && cur < min)
            return $"Current version {current} is below minimum required {policy.MinRequiredTag}.";
        return $"Release {latest} is marked as mandatory.";
    }

    // ---------- asset selection ----------

    /// <summary>Chooses the file to download. Same as V3.2: the release notes asset_name if present, otherwise the first asset by
    /// extension order .msi, .msixbundle, .msix, .exe, .zip, otherwise the first asset. V4 addition: when the release is V4 or later,
    /// a VU-Student-Reporting-V4 installer (.msi first) is preferred over a V3.2 installer, so a stale asset_name copied from the
    /// V3.2 notes can never install V3.2 over V4.</summary>
    public static UpdateAssetInfo? SelectPreferredAsset(IReadOnlyList<UpdateAssetInfo> assets, string? configuredAssetName, string? releaseTag = null)
    {
        if (assets is null || assets.Count == 0) return null;

        var releaseVersion = TryParseVersion(releaseTag);
        if (releaseVersion is not null && releaseVersion.Major >= 4)
        {
            var v4 = assets.Where(a => IsV4Asset(a.Name)).ToList();
            if (v4.Count > 0)
            {
                if (!string.IsNullOrWhiteSpace(configuredAssetName))
                {
                    var named = v4.FirstOrDefault(a => string.Equals(a.Name, configuredAssetName.Trim(), StringComparison.OrdinalIgnoreCase));
                    if (named is not null) return named;
                }
                return ByExtension(v4) ?? v4[0];
            }
        }

        if (!string.IsNullOrWhiteSpace(configuredAssetName))
        {
            var named = assets.FirstOrDefault(a => string.Equals(a.Name, configuredAssetName.Trim(), StringComparison.OrdinalIgnoreCase));
            if (named is not null) return named;
        }
        return ByExtension(assets) ?? assets[0];
    }

    static bool IsV4Asset(string? name) =>
        !string.IsNullOrEmpty(name) && name.Contains("VU-Student-Reporting-V4", StringComparison.OrdinalIgnoreCase);

    static UpdateAssetInfo? ByExtension(IReadOnlyList<UpdateAssetInfo> assets)
    {
        foreach (var ext in ExtensionPriority)
            foreach (var a in assets)
                if (a.Name is not null && a.Name.EndsWith(ext, StringComparison.OrdinalIgnoreCase)) return a;
        return null;
    }

    // ---------- helpers ----------

    static List<UpdateAssetInfo> ParseAssets(JsonElement root)
    {
        var list = new List<UpdateAssetInfo>();
        if (root.TryGetProperty("assets", out var arr) && arr.ValueKind == JsonValueKind.Array)
        {
            foreach (var el in arr.EnumerateArray())
            {
                var url = GetString(el, "browser_download_url");
                if (string.IsNullOrWhiteSpace(url)) continue;
                long size = 0;
                if (el.TryGetProperty("size", out var s) && s.ValueKind == JsonValueKind.Number) s.TryGetInt64(out size);
                list.Add(new UpdateAssetInfo { Name = GetString(el, "name"), DownloadUrl = url, SizeBytes = size });
            }
        }
        return list;
    }

    static string GetString(JsonElement root, string name) =>
        root.TryGetProperty(name, out var p) && p.ValueKind == JsonValueKind.String ? p.GetString() ?? "" : "";

    static string SafePathPart(string? value)
    {
        if (string.IsNullOrWhiteSpace(value)) return "unknown";
        var safe = value;
        foreach (var c in Path.GetInvalidFileNameChars()) safe = safe.Replace(c, '_');
        return string.IsNullOrWhiteSpace(safe) ? "unknown" : safe;
    }

    static Exception Innermost(Exception ex) { while (ex.InnerException is not null) ex = ex.InnerException; return ex; }
}

public sealed class UpdateReleaseInfo
{
    public string TagName { get; set; } = "";
    public string Name { get; set; } = "";
    public string HtmlUrl { get; set; } = "";
    public DateTime? PublishedAt { get; set; }
    public string Body { get; set; } = "";
    public List<UpdateAssetInfo> Assets { get; set; } = new();
}

public sealed class UpdateAssetInfo
{
    public string Name { get; set; } = "";
    public string DownloadUrl { get; set; } = "";
    public long SizeBytes { get; set; }
}

public sealed class UpdateCheckResult
{
    public bool IsSuccessful { get; init; }
    public bool IsUpdateAvailable { get; init; }
    public bool IsMandatory { get; init; }
    public string MandatoryReason { get; init; } = "";
    public string CurrentVersion { get; init; } = "";
    public UpdateReleaseInfo? LatestRelease { get; init; }
    public UpdateAssetInfo? PreferredAsset { get; init; }
    public string ErrorMessage { get; init; } = "";

    public static UpdateCheckResult Failed(string current, string message) =>
        new() { IsSuccessful = false, CurrentVersion = current, ErrorMessage = message };
}

public sealed class UpdateDownloadResult
{
    public bool IsSuccessful { get; init; }
    public string DownloadedFilePath { get; init; } = "";
    public string ErrorMessage { get; init; } = "";
    public static UpdateDownloadResult Failed(string message) => new() { IsSuccessful = false, ErrorMessage = message };
}

/// <summary>19 Dec 2026: the version line in the bottom-right corner of the V4 main window, with the creator credit beside it.
/// The whole label is the hidden login trigger (double-click), the same as the plain v4.0.0 label before.</summary>
public static class VersionCredit
{
    public const string Creator = "Frank Offer";
    public static string LabelText(string versionNumber) => "v" + versionNumber + "  ·  Created by " + Creator;
}
