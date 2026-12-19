using Xunit;

namespace VUSR.V4.Tests;

/// <summary>V4 update (19 Dec 2026): checks the WinForms source for the search popup mouse fix and the scrolling main page. The Windows
/// screens cannot run on the Linux build box, so these read the source that is compiled into the exe.</summary>
public sealed class V4UiSourceTests
{
    static string Src(string file)
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !Directory.Exists(Path.Combine(dir.FullName, "src", "VUSR.V4.App"))) dir = dir.Parent;
        Assert.NotNull(dir);
        return File.ReadAllText(Path.Combine(dir!.FullName, "src", "VUSR.V4.App", file));
    }

    [Fact]
    public void SearchPopup_IsAnInWindowOverlay_AndChoosesOnMouseDown()
    {
        var popup = Src("StudentSearchPopup.cs");
        // 19 Dec 2026: the list is a child control inside the main window, not a separate drop-down window that can take activation
        Assert.Contains("internal sealed class StudentSearchPopup : Panel, IMessageFilter", popup);
        Assert.DoesNotContain("class StudentSearchPopup : ToolStripDropDown", popup);
        Assert.Contains("host.Controls.Add(this);", popup);
        Assert.Contains("protected override void OnMouseDown(MouseEventArgs e)", popup);
        Assert.Contains("protected override void OnMouseClick(MouseEventArgs e)", popup);
        Assert.Contains("Application.AddMessageFilter(this);", popup);
    }

    [Fact]
    public void SearchBox_LostFocus_KeepsPopupWhileMouseIsOverIt_AndKeyboardStillWorks()
    {
        var chrome = Src("TeacherHomeChrome.cs");
        Assert.Contains("_search.LostFocus += (_, _) => OnSearchLostFocus();", chrome);
        Assert.DoesNotContain("_search.LostFocus += (_, _) => HideSearchPopup();", chrome);
        var panel = Src("TeacherHomePanel.cs");
        Assert.Contains("_searchPopup.MouseIsOver", panel);
        Assert.Contains("BeginInvoke", panel);
        foreach (var key in new[] { "Keys.Down or Keys.Up", "Keys.Escape", "Keys.Enter" })
            Assert.Contains(key, panel);
    }

    [Fact]
    public void MainShell_HostsScrollingStudentReportingPage()
    {
        var shell = Src("MainShellForm.cs");
        Assert.Contains("StudentReportingHost.Page(_session)", shell);
        Assert.DoesNotContain("new TeacherHomePanel(_session)", shell);
        Assert.Contains("_bottomBar", shell);
        Assert.Contains("Dock = DockStyle.Bottom", shell);
        Assert.Contains("_homePage?.RefreshEmailDeliveryIndicator()", shell);
        Assert.Contains("_homePage?.RefreshStatus()", shell);
        Assert.Contains("new HubTeachersSiteStore(", shell);
    }

    [Fact]
    public void StudentReportingPage_ScrollsAndFitsOnResize()
    {
        var host = Src("StudentReportingHost.cs");
        Assert.Contains("AutoScroll = true;", host);
        Assert.Contains("SrDpi.Manage(this);", host);
        Assert.Contains("internal void RefreshEmailDeliveryIndicator()", host);
        Assert.Contains("internal void RefreshStatus()", host);
        Assert.Contains("protected override void OnSizeChanged(EventArgs e)", host);
        Assert.Contains("_home.ArrangeFullWidth();", host);
        Assert.Contains("AutoScroll = false;", Src("TeacherHomeChrome.cs"));   // no second scroll bar inside the page
    }

    [Fact]
    public void Startup_ConnectsLikeRetry_AndRetriesAFailedFirstConnection()
    {
        Assert.Contains("await _home.ConnectOnStartupAsync();", Src("StudentReportingHost.cs"));
        var panel = Src("TeacherHomePanel.cs");
        Assert.Contains("internal async Task ConnectOnStartupAsync()", panel);
        Assert.Contains("await RetryConnectionAsync();", panel);
    }

    [Fact]
    public void MainPage_SetsScrollExtentFromContent_AndWheelScrolls()
    {
        var host = Src("StudentReportingHost.cs");
        Assert.Contains("EnsureScrollExtent();", host);
        Assert.Contains("AutoScrollMinSize = min;", host);
        Assert.Contains("if (_home.Height < need) _home.Height = need;", host);
        Assert.Contains("internal bool ScrollByWheel(", host);
        Assert.Contains("Application.AddMessageFilter(this);", Src("MainShellForm.cs"));
    }

    [Fact]
    public void TeachersPanel_AddWritesCertIiiFields()
    {
        var p = Src("TeachersPanel.cs");
        Assert.Contains("HubTeachers.NewTeacherFields(result.Value.Name, result.Value.Email)", p);
        Assert.Contains("[\"Teacher_Full_Name\"] = result.Value.Name", p);
    }
}
