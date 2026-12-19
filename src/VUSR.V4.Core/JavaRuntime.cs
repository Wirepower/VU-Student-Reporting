using System.Diagnostics;
using System.Text;
using System.Linq;
using System.Text.RegularExpressions;

namespace VUSR.SharePoint.Core;

/// <summary>
/// Finds a Java runtime the same way v3.2 does, and picks the newest Java 11+ it can see.
/// The login JAR is class-file version 55, so Java 8 cannot run it.
/// </summary>
public static class JavaRuntime
{
    public const int MinimumMajor = 11;
    public const string Java8Needs11Message = "Java 8 found, Exemplar needs Java 11 or newer";
    public const string JavaNotFoundMessage = "Java was not found. Exemplar needs Java 11 or newer.";

    public sealed record Probe(string Path, int Major, string DisplayVersion, bool? Is64Bit)
    {
        public bool IsCompatible => Major >= MinimumMajor;
    }

    public static string IncompatibleMessage(int major) =>
        major == 8 ? Java8Needs11Message : "Java " + major + " found, Exemplar needs Java 11 or newer";

    public static string DescribeProblem(Probe? compatible, Probe? incompatible)
    {
        if (compatible is not null) return "";
        if (incompatible is not null) return IncompatibleMessage(incompatible.Major);
        return JavaNotFoundMessage;
    }

    public static bool TryParseMajor(string? versionText, out int major)
    {
        major = 0;
        if (string.IsNullOrWhiteSpace(versionText)) return false;

        var legacy = Regex.Match(versionText, "(?:java|openjdk)\\s+version\\s+\"1\\.(\\d+)", RegexOptions.IgnoreCase);
        if (legacy.Success && int.TryParse(legacy.Groups[1].Value, out var parsedLegacy))
        {
            major = parsedLegacy;
            return true;
        }

        var modern = Regex.Match(versionText, "(?:java|openjdk)\\s+version\\s+\"(\\d+)", RegexOptions.IgnoreCase);
        if (modern.Success && int.TryParse(modern.Groups[1].Value, out var parsedModern))
        {
            major = parsedModern;
            return true;
        }

        var fallback = Regex.Match(versionText, "\"(\\d+)(?:\\.\\d+)*");
        if (fallback.Success && int.TryParse(fallback.Groups[1].Value, out var parsedFallback))
        {
            major = parsedFallback;
            return true;
        }

        return false;
    }

    public static bool? ParseIs64Bit(string? versionText)
    {
        if (string.IsNullOrWhiteSpace(versionText)) return null;
        if (Regex.IsMatch(versionText, @"64-[Bb]it")) return true;
        if (Regex.IsMatch(versionText, @"32-[Bb]it")) return false;
        return null;
    }

    public static string? DisplayVersion(string? versionText, int major)
    {
        if (string.IsNullOrWhiteSpace(versionText)) return major.ToString();
        var match = Regex.Match(versionText, "(?:java|openjdk)\\s+version\\s+\"([^\"]+)\"", RegexOptions.IgnoreCase);
        return match.Success ? match.Groups[1].Value : major.ToString();
    }

    public sealed class SearchOptions
    {
        public string? AppDirectory { get; init; }
        public string? PathEnvironment { get; init; }
        public string? JavaHome { get; init; }
        public string? ProgramFiles { get; init; }
        public string? ProgramFilesX86 { get; init; }
        public bool SearchRegistry { get; init; } = true;
        public IEnumerable<string>? ExtraCandidates { get; init; }
    }

    public static IReadOnlyList<string> ListCandidates(string? appDirectory = null) =>
        ListCandidates(new SearchOptions { AppDirectory = appDirectory });

    public static IReadOnlyList<string> ListCandidates(SearchOptions options)
    {
        var candidates = new List<string>();
        void Add(string? path)
        {
            if (string.IsNullOrWhiteSpace(path)) return;
            try { path = Path.GetFullPath(path); } catch { /* keep as given */ }
            if (candidates.Any(existing => string.Equals(existing, path, StringComparison.OrdinalIgnoreCase))) return;
            if (File.Exists(path)) candidates.Add(path);
        }

        var start = string.IsNullOrWhiteSpace(options.AppDirectory) ? AppContext.BaseDirectory : options.AppDirectory;
        var dirs = new List<string>();
        var dir = start;
        for (var i = 0; i < 5 && !string.IsNullOrWhiteSpace(dir); i++)
        {
            dirs.Add(dir!);
            dir = Directory.GetParent(dir!)?.FullName;
        }

        foreach (var baseDir in dirs)
        {
            foreach (var rel in new[]
                     {
                         Path.Combine("jre", "bin"),
                         Path.Combine("runtime", "bin"),
                         Path.Combine("jdk", "bin")
                     })
            {
                AddJavaInDirectory(Path.Combine(baseDir, rel), Add);
            }
        }

        var javaHome = options.JavaHome ?? Environment.GetEnvironmentVariable("JAVA_HOME")?.Trim();
        if (!string.IsNullOrWhiteSpace(javaHome))
        {
            AddJavaInDirectory(Path.Combine(javaHome, "bin"), Add);
            AddJavaInDirectory(Path.Combine(javaHome, "jre", "bin"), Add);
        }

        // Every java.exe / java on PATH — never just the first one.
        var pathEnv = options.PathEnvironment
                      ?? Environment.GetEnvironmentVariable("PATH")
                      ?? Environment.GetEnvironmentVariable("Path")
                      ?? "";
        foreach (var raw in pathEnv.Split(Path.PathSeparator, StringSplitOptions.RemoveEmptyEntries))
        {
            var folder = raw.Trim().Trim('"');
            if (folder.Length == 0) continue;
            AddJavaInDirectory(folder, Add);
        }

        var programFiles = options.ProgramFiles ?? (OperatingSystem.IsWindows() ? Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles) : null);
        var programFilesX86 = options.ProgramFilesX86 ?? (OperatingSystem.IsWindows() ? Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86) : null);
        foreach (var root in new[] { programFiles, programFilesX86 })
        {
            if (string.IsNullOrWhiteSpace(root) || !Directory.Exists(root)) continue;
            foreach (var vendor in new[] { "Microsoft", "Eclipse Adoptium", "Adoptium", "Java", "Zulu", "Amazon Corretto", "BellSoft" })
                ScanVendorFolder(Path.Combine(root, vendor), Add);
        }

        if (options.SearchRegistry && OperatingSystem.IsWindows())
            AddRegistryJavaHomes(Add);

        if (options.ExtraCandidates is not null)
        {
            foreach (var extra in options.ExtraCandidates)
                Add(extra);
        }

        return candidates;
    }

    private static void AddJavaInDirectory(string directory, Action<string?> add)
    {
        if (string.IsNullOrWhiteSpace(directory) || !Directory.Exists(directory)) return;
        add(Path.Combine(directory, "java.exe"));
        add(Path.Combine(directory, "java"));
    }

    private static void ScanVendorFolder(string vendorDir, Action<string?> add)
    {
        if (!Directory.Exists(vendorDir)) return;
        try
        {
            foreach (var sub in Directory.GetDirectories(vendorDir))
            {
                AddJavaInDirectory(Path.Combine(sub, "bin"), add);
                AddJavaInDirectory(Path.Combine(sub, "jre", "bin"), add);
            }
        }
        catch
        {
            // Ignore access errors on install folders.
        }
    }

    public static Probe? Inspect(string javaExecutable)
    {
        return InspectByRunning(javaExecutable) ?? InspectReleaseFile(javaExecutable);
    }

    public static Probe? InspectReleaseFile(string javaExecutable)
    {
        try
        {
            var bin = Path.GetDirectoryName(javaExecutable);
            var home = bin is null ? null : Path.GetDirectoryName(bin);
            if (string.IsNullOrWhiteSpace(home)) return null;
            var release = Path.Combine(home, "release");
            if (!File.Exists(release)) return null;
            var text = File.ReadAllText(release);
            var match = Regex.Match(text, @"JAVA_VERSION=""([^""]+)""");
            if (!match.Success) return null;
            var display = match.Groups[1].Value;
            if (!TryParseMajorFromDisplay(display, out var major)) return null;
            return new Probe(javaExecutable, major, display, Is64Bit: null);
        }
        catch
        {
            return null;
        }
    }

    public static bool TryParseMajorFromDisplay(string display, out int major)
    {
        major = 0;
        if (string.IsNullOrWhiteSpace(display)) return false;
        if (display.StartsWith("1.", StringComparison.Ordinal) && display.Length > 2 && char.IsDigit(display[2]))
        {
            major = display[2] - '0';
            return major > 0;
        }
        var digits = new string(display.TakeWhile(char.IsDigit).ToArray());
        return int.TryParse(digits, out major) && major > 0;
    }

    private static Probe? InspectByRunning(string javaExecutable)
    {
        try
        {
            using var proc = new Process();
            proc.StartInfo.FileName = javaExecutable;
            proc.StartInfo.Arguments = "-version";
            proc.StartInfo.UseShellExecute = false;
            proc.StartInfo.RedirectStandardOutput = true;
            proc.StartInfo.RedirectStandardError = true;
            proc.StartInfo.CreateNoWindow = true;
            proc.StartInfo.StandardOutputEncoding = Encoding.UTF8;
            proc.Start();
            var stdOut = proc.StandardOutput.ReadToEnd();
            var stdErr = proc.StandardError.ReadToEnd();
            if (!proc.WaitForExit(5000))
            {
                try { proc.Kill(entireProcessTree: true); } catch { /* ignore */ }
                return null;
            }

            var combined = ((stdOut ?? "") + "\n" + (stdErr ?? "")).Trim();
            if (!TryParseMajor(combined, out var major)) return null;
            return new Probe(javaExecutable, major, DisplayVersion(combined, major) ?? major.ToString(), ParseIs64Bit(combined));
        }
        catch
        {
            return null;
        }
    }

    public static (Probe? Compatible, Probe? Incompatible) Scan(string? appDirectory = null, IEnumerable<string>? extraCandidates = null) =>
        Scan(new SearchOptions { AppDirectory = appDirectory, ExtraCandidates = extraCandidates });

    public static (Probe? Compatible, Probe? Incompatible) Scan(SearchOptions options)
    {
        Probe? bestCompatible = null;
        Probe? bestIncompatible = null;
        foreach (var candidate in ListCandidates(options))
        {
            var probe = Inspect(candidate);
            if (probe is null) continue;
            if (probe.IsCompatible)
            {
                if (bestCompatible is null || IsNewer(probe, bestCompatible))
                    bestCompatible = probe;
            }
            else if (bestIncompatible is null || IsNewer(probe, bestIncompatible))
            {
                bestIncompatible = probe;
            }
        }

        return (bestCompatible, bestIncompatible);
    }

    private static bool IsNewer(Probe candidate, Probe current)
    {
        if (candidate.Major != current.Major) return candidate.Major > current.Major;
        return string.Compare(candidate.DisplayVersion, current.DisplayVersion, StringComparison.OrdinalIgnoreCase) > 0;
    }

    public static string? GetCompatibleExecutablePath(string? appDirectory = null, IEnumerable<string>? extraCandidates = null) =>
        GetCompatibleExecutablePath(new SearchOptions { AppDirectory = appDirectory, ExtraCandidates = extraCandidates });

    public static string? GetCompatibleExecutablePath(SearchOptions options)
    {
        var (compatible, _) = Scan(options);
        return compatible?.Path;
    }

    public static string FormatChosen(Probe probe) =>
        "Java " + probe.DisplayVersion + " at " + probe.Path;

    private static void AddRegistryJavaHomes(Action<string?> add)
    {
        if (!OperatingSystem.IsWindows()) return;
        try
        {
            var roots = new[] { Microsoft.Win32.Registry.LocalMachine, Microsoft.Win32.Registry.CurrentUser };
            var paths = new[]
            {
                @"SOFTWARE\JavaSoft\JDK",
                @"SOFTWARE\JavaSoft\Java Development Kit",
                @"SOFTWARE\JavaSoft\JRE",
                @"SOFTWARE\JavaSoft\Java Runtime Environment",
                @"SOFTWARE\Eclipse Adoptium\JDK",
                @"SOFTWARE\Eclipse Foundation\JDK",
                @"SOFTWARE\WOW6432Node\JavaSoft\JDK",
                @"SOFTWARE\WOW6432Node\JavaSoft\Java Development Kit",
                @"SOFTWARE\WOW6432Node\JavaSoft\JRE",
                @"SOFTWARE\WOW6432Node\JavaSoft\Java Runtime Environment"
            };

            foreach (var root in roots)
            {
                foreach (var path in paths)
                {
                    using var key = root.OpenSubKey(path);
                    if (key is null) continue;
                    AddJavaHome(key, add);
                    foreach (var subName in key.GetSubKeyNames())
                    {
                        using var sub = key.OpenSubKey(subName);
                        if (sub is not null) AddJavaHome(sub, add);
                    }
                }
            }
        }
        catch
        {
            // Registry access can fail on locked or non-Windows hosts.
        }
    }

    private static void AddJavaHome(Microsoft.Win32.RegistryKey key, Action<string?> add)
    {
        var home = key.GetValue("JavaHome") as string ?? key.GetValue("Path") as string;
        if (string.IsNullOrWhiteSpace(home)) return;
        var exe = Path.Combine(home, "bin", "java.exe");
        if (File.Exists(exe)) add(exe);
        exe = Path.Combine(home, "jre", "bin", "java.exe");
        if (File.Exists(exe)) add(exe);
    }
}
