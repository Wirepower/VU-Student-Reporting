using VUSR.SharePoint.Core;
using Xunit;

namespace VUSR.V4.Tests;

/// <summary>19 Dec 2026 (Frank: Master Admin in the Authorized Teacher list; add an Authorised Teacher checkbox; remove Source). Fictional names only.</summary>
public sealed class AuthorisedTeachersTests
{
    static Dictionary<string, object?> Row(string name, string? authorised = null)
    {
        var d = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["Teacher_Full_Name"] = name, ["Email"] = name.Replace(" ", ".").ToLowerInvariant() + "@example.edu",
            ["Highest_Certificate_Taught"] = "Certificate III"
        };
        if (authorised is not null) d[HubTeachers.AuthorisedField] = authorised;
        return d;
    }

    static string Src(string name)
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !Directory.Exists(Path.Combine(dir.FullName, "src", "VUSR.V4.App"))) dir = dir.Parent;
        return File.ReadAllText(Path.Combine(dir!.FullName, "src", "VUSR.V4.App", name));
    }

    [Fact]
    public void Signers_AreOnlyTickedAuthorisedTeachers_NeverMasterAdmin()
    {
        var rows = new[] { Row("Sample Teacher A", "1"), Row("Sample Teacher B"), Row("Sample Teacher C", "0"), Row("Sample Teacher D", "true") };
        var signers = HubTeachers.AuthorisedSigners(rows);
        Assert.Equal(new[] { "Sample Teacher A", "Sample Teacher D" }, signers.Select(s => s.Name).ToArray());

        var admin = new AccessSession(AccessLevel.FullAdmin, "Master Admin", false);
        var auth = admin.BuildAtsAuthority(signers);
        var names = auth.Choices().Select(s => s.Name).ToList();
        Assert.DoesNotContain("Master Admin", names);
        Assert.Equal(new[] { "Sample Teacher A", "Sample Teacher D" }, names.ToArray());
        Assert.Null(auth.GenerateProblem("Sample Teacher A"));
        Assert.NotNull(auth.GenerateProblem("Master Admin"));
        Assert.NotNull(auth.GenerateProblem("Sample Teacher B"));
        Assert.Empty(admin.BuildAtsAuthority([]).Choices());   // none ticked: list is blank
    }

    [Fact]
    public void HubTeacher_TickIsKeptByMerge_AndStoredOnlyInV4Rows()
    {
        var hub = HubTeachers.ParseAll([("h1", "{\"id\":\"h1\",\"name\":\"Sample Teacher A\",\"email\":\"a@example.edu\"}")]);
        Assert.False(HubTeachers.IsAuthorisedTeacher(hub[0]));   // default: not authorised
        var v4 = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase) { ["ID"] = "7", [HubTeachers.HubIdField] = "h1", ["Teacher_Full_Name"] = "Sample Teacher A", [HubTeachers.AuthorisedField] = "1" };
        var merged = HubTeachers.Merge(hub, [v4]);
        Assert.Single(merged);
        Assert.True(HubTeachers.IsAuthorisedTeacher(merged[0]));
        Assert.Single(HubTeachers.AuthorisedSigners(merged));
        Assert.StartsWith("SELECT", HubTeachers.ReadSql);
        Assert.DoesNotContain("UPDATE", HubTeachers.ReadSql);
    }

    [Fact]
    public void TeachersPanel_HasAuthorisedCheckbox_AndNoSourceColumn()
    {
        var p = Src("TeachersPanel.cs");
        Assert.DoesNotContain("\"Source\"", p);
        Assert.Contains("HeaderText = \"Authorised Teacher\"", p);
        Assert.Contains("Authorised Teacher (can sign Authority to Sit letters)", p);
        Assert.Contains("HubTeachers.AuthorisedSigners(rows)", Src("MainShellForm.cs"));
    }

    [Fact]
    public void MainPageTeacherDropdown_StillListsAllCertIiiTeachers()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !Directory.Exists(Path.Combine(dir.FullName, "src", "VUSR.V4.Core"))) dir = dir.Parent;
        var e = File.ReadAllText(Path.Combine(dir!.FullName, "src", "VUSR.V4.Core", "EmailWorkflow.cs"));
        Assert.DoesNotContain("Authorised_Teacher", e);
        Assert.DoesNotContain("IsAuthorisedTeacher", e);
    }
}
