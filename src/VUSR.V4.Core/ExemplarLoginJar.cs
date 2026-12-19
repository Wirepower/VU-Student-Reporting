using System.Diagnostics;
using System.Reflection;
using System.Text;

namespace VUSR.SharePoint.Core;

/// <summary>
/// Resolves and runs the Exemplar login JAR the same way v3.2 does.
/// Credentials come from environment variables, then saved Settings, then the built-in default.
/// Java 11+ is required (the JAR is class-file version 55). The newest compatible Java is used,
/// not the first java.exe on PATH. The JAR token is kept in memory and is never written to Settings.
/// </summary>
public static class ExemplarLoginJar
{
    public const int MinimumJavaMajor = 11;
    public const int WaitMilliseconds = 15000;
    public const string ProductionJarName = "ExemplarLogin.jar";
    public const string StagingJarName = "ExemplarLoginDev.jar";
    public const string LegacyProductionJarName = "eprofiling-user-login-1.0.jar";
    public const string LegacyStagingJarName = "eprofiling-user-login-1.0-staging.jar";

    public static bool IsStagingBaseUrl(string? baseUrl)
    {
        var value = baseUrl ?? "";
        return value.Equals("staging", StringComparison.OrdinalIgnoreCase)
               || value.Contains("staging", StringComparison.OrdinalIgnoreCase)
               || value.Contains("dev", StringComparison.OrdinalIgnoreCase);
    }

    public static (string? Username, string? Password) EnvironmentCredentials() =>
        ExemplarCredentialSource.FromEnvironment();

    public static (string? Username, string? Password) ResolveLoginCredentials(string? savedUsername = null, string? savedPassword = null) =>
        ExemplarCredentialSource.Resolve(savedUsername, savedPassword);

    public const string WillSignInWithBuiltInLogin = "Will sign in with built-in login";

    public static bool CanAttemptLogin(string? baseUrl, string? appDirectory = null, string? savedUsername = null, string? savedPassword = null, JavaRuntime.SearchOptions? javaSearch = null) =>
        EvaluateReadiness(baseUrl, appDirectory, savedUsername, savedPassword, javaSearch).CanAttempt;

    public static ExemplarLoginReadiness EvaluateReadiness(string? baseUrl, string? appDirectory = null, string? savedUsername = null, string? savedPassword = null, JavaRuntime.SearchOptions? javaSearch = null)
    {
        var (username, password) = ResolveLoginCredentials(savedUsername, savedPassword);
        var hasCredentials = !string.IsNullOrWhiteSpace(username) && !string.IsNullOrWhiteSpace(password);
        var jarPath = GetLoginJarPath(baseUrl, appDirectory);
        var hasJar = !string.IsNullOrWhiteSpace(jarPath);
        var search = javaSearch ?? new JavaRuntime.SearchOptions { AppDirectory = appDirectory };
        var (compatible, incompatible) = JavaRuntime.Scan(search);

        string message;
        if (!hasCredentials)
            message = "Exemplar login is not set up (no built-in or saved login). Enter it in Settings, Exemplar API.";
        else if (!hasJar)
            message = "Login JAR not found (the app should extract the embedded ExemplarLogin.jar).";
        else if (compatible is not null)
            message = WillSignInWithBuiltInLogin + " (" + JavaRuntime.FormatChosen(compatible) + ")";
        else
            message = JavaRuntime.DescribeProblem(compatible, incompatible);

        return new ExemplarLoginReadiness
        {
            HasCredentials = hasCredentials,
            HasJar = hasJar,
            JarPath = jarPath,
            Java = compatible ?? incompatible,
            CanAttempt = hasCredentials && hasJar && compatible is not null,
            Message = message
        };
    }

    public static string? GetLoginJarPath(string? baseUrl, string? appDirectory = null)
    {
        var staging = IsStagingBaseUrl(baseUrl);
        var preferred = staging ? StagingJarName : ProductionJarName;
        var fallback = staging ? ProductionJarName : StagingJarName;
        var legacyPreferred = staging ? LegacyStagingJarName : LegacyProductionJarName;
        var legacyFallback = staging ? LegacyProductionJarName : LegacyStagingJarName;

        var extracted = TryExtractEmbedded(preferred) ?? TryExtractEmbedded(fallback);
        if (extracted is not null) return extracted;

        var envPath = Environment.GetEnvironmentVariable("EXEMPLAR_LOGIN_JAR_PATH");
        if (!string.IsNullOrWhiteSpace(envPath) && File.Exists(envPath))
            return envPath;

        var start = appDirectory;
        if (string.IsNullOrWhiteSpace(start))
            start = AppContext.BaseDirectory;
        var dir = start;
        for (var i = 0; i < 5 && !string.IsNullOrWhiteSpace(dir); i++)
        {
            foreach (var name in new[] { preferred, fallback, legacyPreferred, legacyFallback })
            {
                var candidate = Path.Combine(dir, name);
                if (File.Exists(candidate)) return candidate;
            }
            dir = Directory.GetParent(dir)?.FullName;
        }

        return null;
    }

    public static string? GetJavaExecutablePath(string? appDirectory = null, JavaRuntime.SearchOptions? javaSearch = null) =>
        JavaRuntime.GetCompatibleExecutablePath(javaSearch ?? new JavaRuntime.SearchOptions { AppDirectory = appDirectory });

    public static string? TryRefreshToken(string? baseUrl, out string error, string? appDirectory = null, string? savedUsername = null, string? savedPassword = null, JavaRuntime.SearchOptions? javaSearch = null)
    {
        var attempt = TryRefreshTokenDetailed(baseUrl, appDirectory, savedUsername, savedPassword, javaSearch);
        error = attempt.Error;
        return attempt.Token;
    }

    /// <summary>Runs the login JAR the same way V3.2 does, and records diagnostics (never credentials or the token).</summary>
    public static ExemplarJarAttempt TryRefreshTokenDetailed(string? baseUrl, string? appDirectory = null, string? savedUsername = null, string? savedPassword = null, JavaRuntime.SearchOptions? javaSearch = null)
    {
        var readiness = EvaluateReadiness(baseUrl, appDirectory, savedUsername, savedPassword, javaSearch);
        var attempt = new ExemplarJarAttempt
        {
            JarPath = readiness.JarPath,
            JavaPath = readiness.Java?.Path,
            JavaVersion = readiness.Java?.DisplayVersion
        };

        if (!readiness.HasCredentials)
            return Finish(attempt, error: "Username or password not set.");
        if (string.IsNullOrWhiteSpace(readiness.JarPath))
            return Finish(attempt, error: string.IsNullOrWhiteSpace(readiness.Message) ? "Login JAR not found (add ExemplarLogin.jar or ExemplarLoginDev.jar to the app folder, or set EXEMPLAR_LOGIN_JAR_PATH)." : readiness.Message);
        if (!readiness.JavaCompatible || string.IsNullOrWhiteSpace(readiness.Java?.Path))
            return Finish(attempt, error: readiness.Message);

        var javaExe = readiness.Java!.Path;
        var jarPath = readiness.JarPath!;
        var (username, password) = ResolveLoginCredentials(savedUsername, savedPassword);

        try
        {
            using var proc = new Process();
            proc.StartInfo.FileName = javaExe;
            proc.StartInfo.Arguments = "-jar \"" + jarPath + "\"";
            proc.StartInfo.UseShellExecute = false;
            proc.StartInfo.RedirectStandardOutput = true;
            proc.StartInfo.RedirectStandardError = true;
            proc.StartInfo.CreateNoWindow = true;
            proc.StartInfo.StandardOutputEncoding = Encoding.UTF8;
            // Same as V3.2: EnvironmentVariables with UseShellExecute=false, names "username" and "password".
            proc.StartInfo.EnvironmentVariables["username"] = username ?? "";
            proc.StartInfo.EnvironmentVariables["password"] = password ?? "";
            try
            {
                proc.Start();
            }
            catch (System.ComponentModel.Win32Exception)
            {
                return Finish(attempt, error: JavaRuntime.JavaNotFoundMessage);
            }

            // Read off the UI thread so a waiting click handler cannot deadlock the sync context (M4).
            var outTask = Task.Run(() => proc.StandardOutput.ReadToEnd());
            var errTask = Task.Run(() => proc.StandardError.ReadToEnd());
            if (!proc.WaitForExit(WaitMilliseconds))
            {
                try { proc.Kill(entireProcessTree: true); } catch { /* ignore */ }
                try { proc.WaitForExit(2000); } catch { /* ignore */ }
                attempt.StderrPreview = ExemplarLog.Preview(errTask.IsCompletedSuccessfully ? errTask.Result : "");
                return Finish(attempt, error: "Login JAR timed out.", exitCode: proc.HasExited ? proc.ExitCode : null);
            }

            var output = outTask.GetAwaiter().GetResult();
            var errOut = errTask.GetAwaiter().GetResult();
            attempt.ExitCode = proc.ExitCode;
            attempt.StderrPreview = ExemplarLog.Preview(errOut);

            if (proc.ExitCode != 0)
            {
                if (errOut.Contains("UnsupportedClassVersionError", StringComparison.OrdinalIgnoreCase))
                {
                    var detected = readiness.Java?.Major;
                    var error = detected is > 0
                        ? "Exemplar login requires Java " + MinimumJavaMajor + "+, but this machine is using Java " + detected + ". Install or bundle Java " + MinimumJavaMajor + "+ (jre\\bin\\java.exe)."
                        : "Exemplar login requires Java " + MinimumJavaMajor + "+. Install or bundle Java " + MinimumJavaMajor + "+ (jre\\bin\\java.exe).";
                    return Finish(attempt, error: error);
                }
                var fail = "Login JAR failed (exit " + proc.ExitCode + "). " +
                           (string.IsNullOrWhiteSpace(errOut) ? "Check username/password and staging vs production." : ExemplarLog.Preview(errOut.Trim()));
                return Finish(attempt, error: fail);
            }

            var token = SanitizeToken(output);
            if (token.StartsWith("Bearer ", StringComparison.OrdinalIgnoreCase))
                token = token["Bearer ".Length..].Trim();
            if (string.IsNullOrWhiteSpace(token)
                || token.Equals("null", StringComparison.OrdinalIgnoreCase)
                || token.StartsWith("Auth failed", StringComparison.OrdinalIgnoreCase)
                || token.Contains("Exception", StringComparison.OrdinalIgnoreCase))
            {
                return Finish(attempt, error: "Login JAR authentication failed.");
            }

            var dotCount = token.Count(ch => ch == '.');
            if (token.Length < 20 || dotCount < 2)
                return Finish(attempt, error: "Login JAR returned unexpected output (not a token).");

            attempt.Token = token;
            return Finish(attempt, error: "");
        }
        catch (Exception ex)
        {
            return Finish(attempt, error: "Token refresh error: " + ex.Message);
        }
    }

    private static ExemplarJarAttempt Finish(ExemplarJarAttempt attempt, string error, int? exitCode = null)
    {
        if (exitCode.HasValue && attempt.ExitCode is null)
            attempt.ExitCode = exitCode;
        attempt.Error = error ?? "";
        attempt.TokenReceived = !string.IsNullOrWhiteSpace(attempt.Token);
        ExemplarLog.Write(attempt.ToLogLine());
        if (!attempt.TokenReceived)
            attempt.Token = null;
        return attempt;
    }

    public static string SanitizeToken(string? output)
    {
        if (string.IsNullOrWhiteSpace(output)) return "";
        var line = output.Replace("\r", "").Split('\n')[0].Trim();
        return line;
    }

    public static string? StripBearerPrefix(string? token)
    {
        if (string.IsNullOrWhiteSpace(token)) return null;
        var value = token.Trim();
        if (value.StartsWith("Bearer ", StringComparison.OrdinalIgnoreCase))
            value = value["Bearer ".Length..].Trim();
        return string.IsNullOrWhiteSpace(value) ? null : value;
    }

    private static string? TryExtractEmbedded(string fileName)
    {
        foreach (var assembly in new[] { Assembly.GetEntryAssembly(), typeof(ExemplarLoginJar).Assembly })
        {
            if (assembly is null) continue;
            var name = assembly.GetManifestResourceNames()
                .FirstOrDefault(n => n.EndsWith(fileName, StringComparison.OrdinalIgnoreCase));
            if (name is null) continue;
            var destDir = Path.Combine(Path.GetTempPath(), "ExemplarProfiling");
            Directory.CreateDirectory(destDir);
            var dest = Path.Combine(destDir, fileName);
            try
            {
                using var stream = assembly.GetManifestResourceStream(name);
                if (stream is null) continue;
                using var file = File.Create(dest);
                stream.CopyTo(file);
                return dest;
            }
            catch
            {
                if (File.Exists(dest)) return dest;
            }
        }

        return null;
    }
}

public sealed class ExemplarLoginReadiness
{
    public bool HasCredentials { get; init; }
    public bool HasJar { get; init; }
    public string? JarPath { get; init; }
    public JavaRuntime.Probe? Java { get; init; }
    public bool JavaCompatible => Java?.IsCompatible == true;
    public bool CanAttempt { get; init; }
    public string Message { get; init; } = "";
}

public sealed class ExemplarJarAttempt
{
    public string? Token { get; set; }
    public string Error { get; set; } = "";
    public string? JavaPath { get; set; }
    public string? JavaVersion { get; set; }
    public string? JarPath { get; set; }
    public int? ExitCode { get; set; }
    public string? StderrPreview { get; set; }
    public bool TokenReceived { get; set; }

    public string ToLogLine()
    {
        return "java=" + (JavaPath ?? "(none)") +
               " version=" + (JavaVersion ?? "(unknown)") +
               " jar=" + (JarPath ?? "(none)") +
               " exit=" + (ExitCode.HasValue ? ExitCode.Value.ToString() : "(n/a)") +
               " token=" + (TokenReceived ? "yes" : "no") +
               (string.IsNullOrWhiteSpace(Error) ? "" : " error=" + ExemplarLog.Sanitize(Error)) +
               (string.IsNullOrWhiteSpace(StderrPreview) ? "" : " stderr=" + StderrPreview);
    }

    public string ToStatusText()
    {
        var parts = new List<string>();
        if (TokenReceived) parts.Add("Signed in with the built-in login.");
        else if (!string.IsNullOrWhiteSpace(Error)) parts.Add(Error);
        else parts.Add("Login did not return a token.");
        if (!string.IsNullOrWhiteSpace(JavaPath))
            parts.Add("Java: " + JavaPath + (string.IsNullOrWhiteSpace(JavaVersion) ? "" : " (" + JavaVersion + ")"));
        if (!string.IsNullOrWhiteSpace(JarPath))
            parts.Add("JAR: " + JarPath);
        parts.Add("Exit: " + (ExitCode.HasValue ? ExitCode.Value.ToString() : "(n/a)"));
        parts.Add("Token: " + (TokenReceived ? "yes" : "no"));
        if (!string.IsNullOrWhiteSpace(StderrPreview))
            parts.Add("stderr: " + StderrPreview);
        return string.Join(" ", parts);
    }
}
