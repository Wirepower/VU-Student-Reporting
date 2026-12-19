using VUSR.SharePoint.Core;
using Xunit;

namespace VUSR.V4.Tests;

/// <summary>19 Dec 2026: startup VPN prompt.</summary>
public sealed class VpnStartupPromptTests
{
    static string Src(string name)
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !Directory.Exists(Path.Combine(dir.FullName, "src", "VUSR.V4.App"))) dir = dir.Parent;
        return File.ReadAllText(Path.Combine(dir!.FullName, "src", "VUSR.V4.App", name));
    }

    [Fact]
    public void Continue_Starts_Exit_Stops_AndNoVpnSettingSkipsPrompt()
    {
        Assert.True(VpnStartupPrompt.ShouldStart(true, () => true));
        Assert.False(VpnStartupPrompt.ShouldStart(true, () => false));
        var asked = false;
        Assert.True(VpnStartupPrompt.ShouldStart(false, () => { asked = true; return false; }));
        Assert.False(asked);
        Assert.True(new V4SqlSettings().UsesVpn);   // VPN prompt is on by default
    }

    [Fact]
    public void Prompt_HasFrankWording_AndContinueExitButtons()
    {
        Assert.Equal("VU Student Reporting V4 — VPN Check", VpnStartupPrompt.PromptTitle);
        Assert.Equal("Have you connected to the VPN?", VpnStartupPrompt.HeadingText);
        Assert.Equal("If not, please connect to the VU VPN now and click Continue. Otherwise click Exit to close the app.", VpnStartupPrompt.BodyText);
        var f = Src("VpnStartupPromptForm.cs").Replace("\r\n", "\n");
        Assert.Contains("Text = \"Continue\",\n            DialogResult = DialogResult.OK,", f);
        Assert.Contains("Text = \"Exit\",\n            DialogResult = DialogResult.Cancel,", f);
        Assert.Contains("AcceptButton = cont;", f);
        Assert.Contains("CancelButton = exit;", f);
        Assert.Contains("prompt.ShowDialog() == DialogResult.OK", f);
    }

    [Fact]
    public void Program_AsksBeforeMainWindow_AndUsesVpnGate()
    {
        var p = Src("Program.cs");
        var ask = p.IndexOf("if (!VpnStartupPromptForm.ConfirmBeforeStart()) return;", StringComparison.Ordinal);
        var run = p.IndexOf("Application.Run(new MainShellForm())", StringComparison.Ordinal);
        Assert.True(ask >= 0 && run > ask);
        Assert.Contains("V4SqlSettings.Load().UsesVpn", Src("VpnStartupPromptForm.cs"));
    }
}
