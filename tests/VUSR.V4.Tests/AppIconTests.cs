using System.Reflection;
using System.Reflection.Metadata;
using System.Reflection.PortableExecutable;
using Xunit;

namespace VUSR.V4.Tests;

/// <summary>19 Dec 2026: checks the Option A custom app icon is built into the V4 app (exe icon + embedded icon resource for the
/// window title bars). The Windows screens cannot run on the Linux build box, so this reads the compiled assembly.</summary>
public sealed class AppIconTests
{
    static string Root()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !Directory.Exists(Path.Combine(dir.FullName, "src", "VUSR.V4.App"))) dir = dir.Parent;
        Assert.NotNull(dir);
        return dir!.FullName;
    }

    static string BuiltApp()
    {
        var root = Root();
        var candidates = new[]
        {
            Path.Combine(root, "src", "VUSR.V4.App", "bin", "Release", "net8.0-windows", "VU-Student-Reporting-V4.dll"),
            Path.Combine(root, "src", "VUSR.V4.App", "bin", "Debug", "net8.0-windows", "VU-Student-Reporting-V4.dll"),
        };
        var found = candidates.Where(File.Exists).OrderByDescending(File.GetLastWriteTimeUtc).FirstOrDefault();
        Assert.NotNull(found);
        return found!;
    }

    [Fact]
    public void IconFiles_Exist_AndIcoHasSevenSizes()
    {
        var assets = Path.Combine(Root(), "src", "VUSR.V4.App", "Assets");
        var png = File.ReadAllBytes(Path.Combine(assets, "app-icon.png"));
        Assert.True(png.Length > 1000);
        Assert.Equal(new byte[] { 0x89, 0x50, 0x4E, 0x47 }, png[..4]);
        Assert.Equal(6, png[25]);   // PNG colour type 6 = RGBA (has transparency)

        var ico = File.ReadAllBytes(Path.Combine(assets, "app-icon.ico"));
        Assert.Equal(1, BitConverter.ToUInt16(ico, 2));
        int n = BitConverter.ToUInt16(ico, 4);
        var sizes = Enumerable.Range(0, n).Select(i => { int w = ico[6 + 16 * i]; return w == 0 ? 256 : w; }).OrderBy(x => x).ToArray();
        Assert.Equal(new[] { 16, 24, 32, 48, 64, 128, 256 }, sizes);
    }

    [Fact]
    public void EmbeddedIconResource_LoadsCleanly_AndIsNonEmpty()
    {
        using var fs = File.OpenRead(BuiltApp());
        using var pe = new PEReader(fs);
        var md = pe.GetMetadataReader();
        Assert.True(pe.PEHeaders.CorHeader!.ResourcesDirectory.Size > 0, "no managed resources");
        var res = pe.GetSectionData(pe.PEHeaders.CorHeader.ResourcesDirectory.RelativeVirtualAddress).GetReader();

        byte[]? icon = null;
        foreach (var h in md.ManifestResources)
        {
            var r = md.GetManifestResource(h);
            if (md.GetString(r.Name) != "VUSR.V4.App.Assets.app-icon.ico") continue;
            Assert.True(r.Implementation.IsNil, "icon should be embedded, not linked");
            res.Offset = (int)r.Offset;
            int len = res.ReadInt32();
            icon = res.ReadBytes(len);
        }
        Assert.NotNull(icon);
        Assert.True(icon!.Length > 1000, $"embedded icon too small: {icon.Length}");
        Assert.Equal(File.ReadAllBytes(Path.Combine(Root(), "src", "VUSR.V4.App", "Assets", "app-icon.ico")), icon);
    }

    [Fact]
    public void Forms_UseTheAppIcon()
    {
        var app = Path.Combine(Root(), "src", "VUSR.V4.App");
        Assert.Contains("<ApplicationIcon>Assets\\app-icon.ico</ApplicationIcon>", File.ReadAllText(Path.Combine(app, "VUSR.V4.App.csproj")));
        Assert.Contains("AppIcon.Apply(form);", File.ReadAllText(Path.Combine(app, "UiTheme.cs")));
        foreach (var f in new[] { "MainShellForm.cs", "SettingsForm.cs", "VpnStartupPromptForm.cs" })
            Assert.Contains("AppIcon.Apply(this);", File.ReadAllText(Path.Combine(app, f)));
    }
}
