using VUSR.SharePoint.Core;
using Xunit;

namespace VUSR.V4.Tests;

/// <summary>19 Dec 2026: startup connection status used to decide whether the automatic retries go on.</summary>
public sealed class StartupConnectTests
{
    [Fact]
    public void Connected_IsRecognised_AndErrorsAreNot()
    {
        Assert.True(SharePointConnectionStatus.IsConnected("Connected"));
        Assert.False(SharePointConnectionStatus.IsConnected("Could not reach SQL Server 'server' (port 1433). Check that your VU VPN is connected and try again."));
        Assert.False(SharePointConnectionStatus.IsConnected(SharePointConnectionStatus.CheckingSql));
        Assert.False(SharePointConnectionStatus.IsConnected(TeacherRoster.NoImportedBlockGroups));
    }

    [Fact]
    public void StartupRetry_SourceHasSeveralAttemptsWithPauses()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !Directory.Exists(Path.Combine(dir.FullName, "src", "VUSR.V4.App"))) dir = dir.Parent;
        var panel = File.ReadAllText(Path.Combine(dir!.FullName, "src", "VUSR.V4.App", "TeacherHomePanel.cs"));
        Assert.Contains("internal const int StartupAttempts = 4;", panel);
        Assert.Contains("StartupRetryDelaysMs", panel);
    }
}
