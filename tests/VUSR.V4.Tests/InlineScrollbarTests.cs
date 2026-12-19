using Xunit;

namespace VUSR.V4.Tests;

/// <summary>19 Dec 2026 (Frank: Student Unit Report had 2 scroll bars).</summary>
public sealed class InlineScrollbarTests
{
    static string Src(string name)
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !Directory.Exists(Path.Combine(dir.FullName, "src", "VUSR.V4.App"))) dir = dir.Parent;
        return File.ReadAllText(Path.Combine(dir!.FullName, "src", "VUSR.V4.App", name));
    }

    [Fact]
    public void PageScrollBar_StaysOffWhileInlineReportIsOpen_AndReturnsOnClose()
    {
        var host = Src("StudentReportingHost.cs");
        Assert.Contains("internal bool InlineReportOpen => Controls.OfType<StudentUnitsInlineHost>().Any();", host);
        Assert.Contains("if (InlineReportOpen)", host);
        var inline = Src("StudentUnitsInline.cs");
        Assert.Contains("page.AutoScroll = false;", inline);
        Assert.Contains("homePage.EnsureScrollExtent();", inline);
        // the wheel filter only scrolls the page when the page's own scroll bar is showing
        Assert.Contains("if (!AutoScroll || !VerticalScroll.Visible || !IsHandleCreated) return false;", host);
    }
}
