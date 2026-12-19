using System.Net;
using System.Text;
using VUSR.SharePoint.Core;
using Xunit;

namespace VUSR.V4.Tests;

/// <summary>19 Dec 2026: Check for Updates (same GitHub Releases mechanism as V3.2) and the "Created by Frank Offer" credit.</summary>
public sealed class UpdateCheckTests
{
    // Shaped like the real Wirepower/VU-Student-Reporting releases/latest reply (v3.2, published 26 Jun 2026).
    static string Release(string tag, string body = "", params (string Name, long Size)[] assets)
    {
        var list = string.Join(",", assets.Select(a =>
            $"{{\"name\":\"{a.Name}\",\"size\":{a.Size},\"browser_download_url\":\"https://github.com/Wirepower/VU-Student-Reporting/releases/download/{tag}/{a.Name}\"}}"));
        var escapedBody = body.Replace("\\", "\\\\").Replace("\"", "\\\"").Replace("\r", "\\r").Replace("\n", "\\n");
        return $"{{\"tag_name\":\"{tag}\",\"name\":\"{tag}\",\"html_url\":\"https://github.com/Wirepower/VU-Student-Reporting/releases/tag/{tag}\"," +
               $"\"published_at\":\"2026-06-26T01:13:24Z\",\"body\":\"{escapedBody}\",\"assets\":[{list}]}}";
    }

    const string V32Notes = "Release notes\r\n# min_required_tag not set\r\n\r\n# asset_name: preferred installer asset selected by in-app updater.\r\nasset_name=StudentAttendanceReporting-Setup.msi\r\n";

    [Theory]
    [InlineData("4.0.0", "v3.2", false)]
    [InlineData("4.0.0", "V3.1", false)]
    [InlineData("4.0.0", "v3.2.9", false)]
    [InlineData("4.0.0", "v3.3.0-test4", false)]
    [InlineData("4.0.0", "4.0.0", false)]
    [InlineData("4.0.0", "v4.0.0", false)]
    [InlineData("4.0.0", "v4.0", false)]
    [InlineData("4.0.0", "v4.0.0-beta", false)]
    [InlineData("4.0.0", "4.0.1", true)]
    [InlineData("4.0.0", "v4.0.1", true)]
    [InlineData("4.0.0", "4.1.0", true)]
    [InlineData("4.0.0", "v4.1.0", true)]
    [InlineData("4.0.0", "v5", true)]
    [InlineData("4.0.0", "", false)]
    [InlineData("4.0.0", "latest", false)]
    public void Update_OnlyWhenReleaseIsStrictlyNewer(string current, string latest, bool expected) =>
        Assert.Equal(expected, GitHubUpdateChecker.IsNewer(current, latest));

    [Fact]
    public void LatestV32Release_IsNotOfferedToV4()
    {
        var r = GitHubUpdateChecker.Evaluate(Release("v3.2", V32Notes,
            ("StudentAttendanceReporting-Setup.msi", 100), ("StudentAttendanceReporting.exe", 90)), "4.0.0");
        Assert.True(r.IsSuccessful);
        Assert.False(r.IsUpdateAvailable);
        Assert.False(r.IsMandatory);
        Assert.Equal("v3.2", r.LatestRelease!.TagName);
    }

    [Fact]
    public void NewerV4Release_IsOffered_WithV4Msi()
    {
        var r = GitHubUpdateChecker.Evaluate(Release("v4.1.0", "asset_name=VU-Student-Reporting-V4.msi",
            ("VU-Student-Reporting-V4.0.0.zip", 5), ("VU-Student-Reporting-V4.exe", 6), ("VU-Student-Reporting-V4.msi", 7)), "4.0.0");
        Assert.True(r.IsUpdateAvailable);
        Assert.Equal("VU-Student-Reporting-V4.msi", r.PreferredAsset!.Name);
        Assert.Equal("https://github.com/Wirepower/VU-Student-Reporting/releases/download/v4.1.0/VU-Student-Reporting-V4.msi", r.PreferredAsset.DownloadUrl);
    }

    [Fact]
    public void SameMechanismAsV32_EndpointAndHeaders()
    {
        Assert.Equal("https://api.github.com/repos/Wirepower/VU-Student-Reporting/releases/latest", GitHubUpdateChecker.LatestReleaseUrl);
        var v32 = File.ReadAllText("/workspace/app_builds/VU-Student-Reporting/UpdateModule.vb");
        Assert.Contains("Private Const GitHubOwner As String = \"Wirepower\"", v32);
        Assert.Contains("Private Const GitHubRepo As String = \"VU-Student-Reporting\"", v32);
        Assert.Contains("releases/latest", v32);
    }

    [Fact]
    public void AssetSelection_FollowsV32Rules()
    {
        UpdateAssetInfo A(string n) => new() { Name = n, DownloadUrl = "https://x/" + n };
        // asset_name from the notes wins (V3.2)
        Assert.Equal("b.exe", GitHubUpdateChecker.SelectPreferredAsset(new[] { A("a.msi"), A("b.exe") }, "b.exe", "v3.2")!.Name);
        // otherwise .msi, .msixbundle, .msix, .exe, .zip
        Assert.Equal("a.msi", GitHubUpdateChecker.SelectPreferredAsset(new[] { A("z.zip"), A("e.exe"), A("a.msi") }, null, "v3.2")!.Name);
        Assert.Equal("e.exe", GitHubUpdateChecker.SelectPreferredAsset(new[] { A("z.zip"), A("e.exe") }, "missing.msi", "v3.2")!.Name);
        Assert.Equal("z.zip", GitHubUpdateChecker.SelectPreferredAsset(new[] { A("notes.txt"), A("z.zip") }, null, "v3.2")!.Name);
        Assert.Equal("notes.txt", GitHubUpdateChecker.SelectPreferredAsset(new[] { A("notes.txt") }, null, "v3.2")!.Name);
        Assert.Null(GitHubUpdateChecker.SelectPreferredAsset(Array.Empty<UpdateAssetInfo>(), null, "v4.1"));
    }

    [Fact]
    public void AssetSelection_V4Release_PrefersV4InstallerOverStaleV32AssetName()
    {
        UpdateAssetInfo A(string n) => new() { Name = n, DownloadUrl = "https://x/" + n };
        var assets = new[] { A("StudentAttendanceReporting-Setup.msi"), A("VU-Student-Reporting-V4.0.1.zip"), A("VU-Student-Reporting-V4.msi") };
        Assert.Equal("VU-Student-Reporting-V4.msi",
            GitHubUpdateChecker.SelectPreferredAsset(assets, "StudentAttendanceReporting-Setup.msi", "v4.0.1")!.Name);
        // A V4 release with only V3.2-named files falls back to the V3.2 rules.
        Assert.Equal("StudentAttendanceReporting-Setup.msi",
            GitHubUpdateChecker.SelectPreferredAsset(new[] { A("StudentAttendanceReporting-Setup.msi") }, null, "v4.0.1")!.Name);
    }

    [Fact]
    public void Policy_MandatoryOnlyWhenNewerOrBelowMinimum()
    {
        var forced32 = GitHubUpdateChecker.Evaluate(Release("v3.2", "force_update=true"), "4.0.0");
        Assert.False(forced32.IsMandatory);   // older release can never force V4 to close
        var minNewer = GitHubUpdateChecker.Evaluate(Release("v4.2.0", "min_required_tag=v4.1.0"), "4.0.0");
        Assert.True(minNewer.IsUpdateAvailable);
        Assert.True(minNewer.IsMandatory);
        var forcedNewer = GitHubUpdateChecker.Evaluate(Release("v4.0.1", "force-update: yes"), "4.0.0");
        Assert.True(forcedNewer.IsMandatory);
        var normal = GitHubUpdateChecker.Evaluate(Release("v4.0.1", V32Notes), "4.0.0");
        Assert.True(normal.IsUpdateAvailable);
        Assert.False(normal.IsMandatory);
    }

    [Fact]
    public void BadReply_IsAFailureNotACrash()
    {
        Assert.False(GitHubUpdateChecker.Evaluate("not json", "4.0.0").IsSuccessful);
        Assert.False(GitHubUpdateChecker.Evaluate("[]", "4.0.0").IsSuccessful);
        Assert.False(GitHubUpdateChecker.Evaluate("{\"message\":\"Not Found\"}", "4.0.0").IsSuccessful);
    }

    sealed class StubHandler : HttpMessageHandler
    {
        readonly Func<HttpRequestMessage, HttpResponseMessage> _f;
        public HttpRequestMessage? Last;
        public StubHandler(Func<HttpRequestMessage, HttpResponseMessage> f) => _f = f;
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            Last = request;
            return Task.FromResult(_f(request));
        }
    }

    [Fact]
    public async Task Check_SendsV32Headers_AndReadsRelease()
    {
        var stub = new StubHandler(_ => new HttpResponseMessage(HttpStatusCode.OK)
        { Content = new StringContent(Release("v4.0.1", "", ("VU-Student-Reporting-V4.msi", 3)), Encoding.UTF8, "application/json") });
        var r = await new GitHubUpdateChecker(stub).CheckAsync("4.0.0");
        Assert.True(r.IsSuccessful);
        Assert.True(r.IsUpdateAvailable);
        Assert.Equal(GitHubUpdateChecker.LatestReleaseUrl, stub.Last!.RequestUri!.ToString());
        Assert.Contains("StudentAttendanceReporting/1.0", stub.Last.Headers.UserAgent.ToString());
        Assert.Contains("application/vnd.github+json", stub.Last.Headers.Accept.ToString());
    }

    [Fact]
    public async Task Check_NetworkOrServerFailure_IsGraceful()
    {
        var offline = new StubHandler(_ => throw new HttpRequestException("No such host is known"));
        var r1 = await new GitHubUpdateChecker(offline).CheckAsync("4.0.0");
        Assert.False(r1.IsSuccessful);
        Assert.False(r1.IsUpdateAvailable);
        Assert.Contains("Could not reach GitHub", r1.ErrorMessage);

        var limited = new StubHandler(_ => new HttpResponseMessage(HttpStatusCode.Forbidden) { ReasonPhrase = "rate limit" });
        var r2 = await new GitHubUpdateChecker(limited).CheckAsync("4.0.0");
        Assert.False(r2.IsSuccessful);
        Assert.Contains("403", r2.ErrorMessage);
    }

    [Fact]
    public async Task Download_SavesAsset_AndRejectsIncompleteFile()
    {
        var dir = Path.Combine(Path.GetTempPath(), "vusr-v4-update-test-" + Guid.NewGuid().ToString("N"));
        try
        {
            var payload = Encoding.UTF8.GetBytes("fake msi bytes");
            var ok = new StubHandler(_ => new HttpResponseMessage(HttpStatusCode.OK) { Content = new ByteArrayContent(payload) });
            var check = GitHubUpdateChecker.Evaluate(Release("v4.0.1", "", ("VU-Student-Reporting-V4.msi", payload.Length)), "4.0.0");
            var d = await new GitHubUpdateChecker(ok).DownloadAsync(check, dir);
            Assert.True(d.IsSuccessful, d.ErrorMessage);
            Assert.Equal(payload, File.ReadAllBytes(d.DownloadedFilePath));
            Assert.EndsWith(Path.Combine("VUStudentReporting-V4", "updates", "v4.0.1", "VU-Student-Reporting-V4.msi"), d.DownloadedFilePath);

            var shortFile = GitHubUpdateChecker.Evaluate(Release("v4.0.2", "", ("VU-Student-Reporting-V4.msi", payload.Length + 10)), "4.0.0");
            var d2 = await new GitHubUpdateChecker(ok).DownloadAsync(shortFile, dir);
            Assert.False(d2.IsSuccessful);

            var none = GitHubUpdateChecker.Evaluate(Release("v4.0.3"), "4.0.0");
            Assert.False((await new GitHubUpdateChecker(ok).DownloadAsync(none, dir)).IsSuccessful);
        }
        finally { if (Directory.Exists(dir)) Directory.Delete(dir, true); }
    }

    static string AppSrc(string file) => File.ReadAllText(Path.Combine(Root(), "src", "VUSR.V4.App", file));
    static string Root()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !Directory.Exists(Path.Combine(dir.FullName, "src", "VUSR.V4.App"))) dir = dir.Parent;
        Assert.NotNull(dir);
        return dir!.FullName;
    }

    [Fact]
    public void VersionLabel_ShowsCreatorCredit_AndKeepsHiddenLoginDoubleClick()
    {
        Assert.Equal("v4.0.0  ·  Created by Frank Offer", VersionCredit.LabelText("4.0.0"));
        var shell = AppSrc("MainShellForm.cs");
        Assert.Contains("Text = VersionCredit.LabelText(AppVersion.Number),", shell);
        Assert.Contains("_versionLabel.DoubleClick += (_, _) => PromptHiddenLogin();", shell);
        Assert.Contains("_bottomBar.Controls.Add(_versionLabel);", shell);
        Assert.Contains("if (keyData == (Keys.Control | Keys.Shift | Keys.L))", shell);
        // The credit is not added to email signatures / AppVersion.Current.
        Assert.DoesNotContain("Created by", File.ReadAllText(Path.Combine(Root(), "src", "VUSR.V4.Core", "AppVersion.cs")));
    }

    [Fact]
    public void MainWindow_HasCheckForUpdatesButton_AndStartupCheck_WithV4Icon()
    {
        var shell = AppSrc("MainShellForm.cs");
        Assert.Contains("Text = \"Check for Updates\"", shell);
        Assert.Contains("_topBar.Controls.Add(_updatesBtn);", shell);
        Assert.Contains("UpdateFlow.RunAsync(this, showNoUpdateMessage: true)", shell);
        Assert.Contains("UpdateFlow.RunStartupCheckAsync(this)", shell);
        var flow = AppSrc("UpdateFlow.cs");
        Assert.Contains("AppIcon.Apply(this);", flow);
        Assert.Contains("AppIcon.Apply(progress);", flow);
        Assert.Contains("Your application is up to date.", flow);
        Assert.Contains("Do you want to download and launch this update now?", flow);
        Assert.Contains("<Version>4.0.0</Version>", AppSrc("VUSR.V4.App.csproj"));
    }
}
