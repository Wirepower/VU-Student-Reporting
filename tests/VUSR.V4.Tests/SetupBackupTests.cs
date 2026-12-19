using System.Text.Json.Nodes;
using VUSR.SharePoint.Core;
using Xunit;

namespace VUSR.V4.Tests;

/// <summary>19 Dec 2026: Backup Setup / Restore Setup / Copy Setup from Hub DB.</summary>
public class SetupBackupTests
{
    static Dictionary<string, object?> Row(params (string K, object? V)[] f) =>
        f.ToDictionary(x => x.K, x => x.V, StringComparer.OrdinalIgnoreCase);

    static Dictionary<string, object?> HubTeacher(string id, string name, string e, string email) => Row(
        ("ID", "hub:" + id), ("HubTeacherId", id), ("Title", name), ("Teacher_Full_Name", name), ("E_Number", e),
        ("Email", email), ("Highest_Certificate_Taught", "Certificate III"), ("V4_Source", "Hub"));

    static async Task<InMemorySiteStore> SourceAsync()
    {
        var s = new InMemorySiteStore();
        foreach (var name in V4SetupBackupService.SetupLists.Where(n => n != "SAR_AccessPasswords"))
            s.SeedExistingList(name);
        s.SeedExistingList("SAR_AccessPasswords");
        foreach (var name in V4SetupBackupService.StudentDataLists.Where(n => n is not ("SAR_Imports" or "SAR_LeaForms")))
            s.SeedExistingList(name);
        await s.AddItemsAsync("SAR_Settings", [Row(("Title", "Settings"), ("SwpLetThreshold", 80L), ("LepThreshold", 95L))]);
        await s.AddItemsAsync("SAR_EmailSettings", [Row(("SendTo", "Admin"), ("EmailAddress", "admin@example.test"))]);
        await s.AddItemsAsync("SAR_EmailTemplates", [Row(("Title", "Authority to Sit - LEP"), ("EmailSubject", "LEP"), ("EmailBody", "<p>x</p>"))]);
        await s.AddItemsAsync("SAR_Qualifications", [Row(("Title", "UEE30820"))]);
        await s.AddItemsAsync("SAR_UEE30820units", [Row(("Unit_Code", "UEECD0007"))]);
        await s.AddItemsAsync("SAR_AccessPasswords", [Row(("Title", "Front desk"), ("PasswordSalt", "c2FsdA=="), ("PasswordHash", "aGFzaA=="), ("Iterations", 100000L))]);
        await s.AddItemsAsync("SAR_Owners", [Row(("UserPrincipalName", "owner@example.test"))]);
        // V4 teacher rows: Hub teacher B edited + authorised, Hub teacher C removed, one V4-only teacher authorised
        await s.AddItemsAsync("SAR_TeacherList", [
            Row(("HubTeacherId", "b"), ("Title", "Bea Hub"), ("Teacher_Full_Name", "Bea Hub"), ("E_Number", "E2"), ("Authorised_Teacher", "1")),
            Row(("HubTeacherId", "c"), ("Title", "Cal Gone"), ("Teacher_Full_Name", "Cal Gone"), ("E_Number", "E3"), ("V4_Removed", "1")),
            Row(("Title", "Dee V4"), ("Teacher_Full_Name", "Dee V4"), ("Email", "dee@example.test"), ("Authorised_Teacher", "1")),
        ]);
        // student data that must never be exported
        await s.AddItemsAsync("SAR_StudentLogs", [Row(("Student ID", "S-SECRET-1"))]);
        await s.AddItemsAsync("SAR_AgreementsDetails", [Row(("Student ID", "S-SECRET-2"))]);
        await s.AddItemsAsync("SAR_ProgressHistory", [Row(("Student ID", "S-SECRET-3"))]);
        return s;
    }

    static readonly IReadOnlyList<IReadOnlyDictionary<string, object?>> Hub =
    [
        HubTeacher("a", "Amy Hub", "E1", "amy@example.test"),
        HubTeacher("b", "Bea Hub", "E2", "bea@example.test"),
        HubTeacher("c", "Cal Gone", "E3", "cal@example.test"),
    ];

    [Fact]
    public void AllowList_HasEverySetupList_AndNoStudentData()
    {
        foreach (var n in new[] { "SAR_Settings", "SAR_EmailSettings", "SAR_EmailTemplates", "SAR_Qualifications", "SAR_UEE30820units", "SAR_AccessPasswords", "SAR_TeacherList", "SAR_Owners" })
            Assert.Contains(n, V4SetupBackupService.SetupLists);
        foreach (var n in V4SetupBackupService.StudentDataLists)
            Assert.DoesNotContain(n, V4SetupBackupService.SetupLists, StringComparer.OrdinalIgnoreCase);
        foreach (var n in new[] { "SAR_AgreementsDetails", "SAR_StudentLogs", "SAR_StudentEmploymentStatus", "SAR_ElectricalResit", "SAR_StudentUnitFlags", "SAR_ProgressHistory", "SAR_ExemplarProfilingStudentDB", "SAR_LeaForms", "SAR_Imports" })
            Assert.False(V4SetupBackupService.IsSetupList(n));
        // every schema list is classified either as setup or as student data
        foreach (var l in SharePointSchema.Lists.Select(l => l.Title))
            Assert.True(V4SetupBackupService.IsSetupList(l) || V4SetupBackupService.StudentDataLists.Contains(l), l + " not classified");
    }

    [Fact]
    public void TeacherMerge_FlattensHubAndV4_KeepsAuthorised_OmitsRemoved()
    {
        var v4 = new List<IReadOnlyDictionary<string, object?>>
        {
            Row(("HubTeacherId", "b"), ("Title", "Bea Hub"), ("E_Number", "E2"), ("Authorised_Teacher", "1")),
            Row(("HubTeacherId", "c"), ("Title", "Cal Gone"), ("E_Number", "E3"), ("V4_Removed", "1")),
            Row(("Title", "Dee V4"), ("Authorised_Teacher", "1")),
        };
        var flat = V4SetupBackupService.FlattenTeachers(Hub, v4);
        var visible = flat.Where(r => !HubTeachers.IsRemoved(r)).ToList();
        Assert.Equal(new[] { "Amy Hub", "Bea Hub", "Dee V4" }, visible.Select(HubTeachers.NameOf).OrderBy(x => x));
        Assert.False(HubTeachers.IsAuthorisedTeacher(visible.Single(r => HubTeachers.NameOf(r) == "Amy Hub")));
        Assert.True(HubTeachers.IsAuthorisedTeacher(visible.Single(r => HubTeachers.NameOf(r) == "Bea Hub")));
        Assert.True(HubTeachers.IsAuthorisedTeacher(visible.Single(r => HubTeachers.NameOf(r) == "Dee V4")));
        Assert.All(flat, r =>
        {
            Assert.False(r.ContainsKey("HubTeacherId"));
            Assert.False(r.ContainsKey("V4_Source"));
            Assert.False(r.ContainsKey("ID"));
        });
        Assert.DoesNotContain(visible, r => HubTeachers.NameOf(r) == "Cal Gone");

        // restored into a blank DB (no HubItems): same teachers and ticks
        var mergedBlank = HubTeachers.Merge([], flat.Select(r => (IReadOnlyDictionary<string, object?>)r).ToList());
        Assert.Equal(3, mergedBlank.Count);
        Assert.Equal(2, mergedBlank.Count(HubTeachers.IsAuthorisedTeacher));

        // restored into a DB that still has HubItems: removed Hub teacher stays hidden
        var mergedHub = HubTeachers.Merge(Hub, flat.Select(r => (IReadOnlyDictionary<string, object?>)r).ToList());
        Assert.DoesNotContain(mergedHub, r => HubTeachers.NameOf(r) == "Cal Gone");
        Assert.Equal(3, mergedHub.Count);
        Assert.Equal(2, mergedHub.Count(HubTeachers.IsAuthorisedTeacher));
    }

    [Fact]
    public async Task Export_ContainsOnlySetupLists_AndNoStudentIds()
    {
        var src = await SourceAsync();
        var ex = await V4SetupBackupService.ExportSetupAsync(src, "ElectrotechnologyHUB", _ => Task.FromResult(Hub));
        var root = JsonNode.Parse(ex.Json)!.AsObject();
        Assert.Equal(1, (int)root["schemaVersion"]!);
        Assert.Equal("ElectrotechnologyHUB", (string)root["sourceDatabase"]!);
        Assert.NotNull(root["exportedUtc"]);
        var names = root["lists"]!.AsArray().Select(l => (string)l!["name"]!).ToList();
        Assert.All(names, n => Assert.True(V4SetupBackupService.IsSetupList(n)));
        Assert.Equal(8, names.Count);
        Assert.DoesNotContain("S-SECRET", ex.Json);
        Assert.Equal(3, ex.TeacherCount);
        Assert.Contains("aGFzaA==", ex.Json);   // password hash carried over
    }

    [Fact]
    public async Task RoundTrip_IntoBlankDatabase_PreservesEverySetupListAndAuthorisedTicks()
    {
        var src = await SourceAsync();
        var ex = await V4SetupBackupService.ExportSetupAsync(src, "ElectrotechnologyHUB", _ => Task.FromResult(Hub));

        var target = new InMemorySiteStore();   // brand-new blank database
        var ensured = false;
        var res = await V4SetupBackupService.RestoreSetupAsync(target, "StudentReporting", ex.Json, _ => { ensured = true; return Task.FromResult("created"); });
        Assert.True(ensured);
        Assert.Equal(8, res.RestoredLists.Count);
        Assert.StartsWith("Restored 8 setup lists (", res.Summary);
        Assert.Contains("into StudentReporting", res.Summary);

        foreach (var name in V4SetupBackupService.SetupLists.Where(n => n != "SAR_TeacherList"))
        {
            var a = (await src.GetItemsAsync(name)).Select(r => r.Where(kv => kv.Key != "ID").OrderBy(kv => kv.Key).Select(kv => kv.Key + "=" + kv.Value));
            var b = (await target.GetItemsAsync(name)).Select(r => r.Where(kv => kv.Key != "ID").OrderBy(kv => kv.Key).Select(kv => kv.Key + "=" + kv.Value));
            Assert.Equal(a.Select(x => string.Join("|", x)), b.Select(x => string.Join("|", x)));
        }
        Assert.False(await target.ExistsAsync("SAR_StudentLogs"));

        var teachers = HubTeachers.Merge([], await target.GetItemsAsync("SAR_TeacherList"));
        Assert.Equal(new[] { "Amy Hub", "Bea Hub", "Dee V4" }, teachers.Select(HubTeachers.NameOf).OrderBy(x => x));
        Assert.Equal(new[] { "Bea Hub", "Dee V4" }, teachers.Where(HubTeachers.IsAuthorisedTeacher).Select(HubTeachers.NameOf).OrderBy(x => x));

        // exporting the restored database again gives the same setup
        var again = await V4SetupBackupService.ExportSetupAsync(target, "StudentReporting");
        Assert.Equal(V4SetupBackupService.Parse(ex.Json).Lists.Sum(l => l.Items.Count), V4SetupBackupService.Parse(again.Json).Lists.Sum(l => l.Items.Count));
    }

    [Fact]
    public async Task Restore_ReplacesExistingSetupRows_AndLeavesStudentDataAlone()
    {
        var src = await SourceAsync();
        var ex = await V4SetupBackupService.ExportSetupAsync(src, "ElectrotechnologyHUB", _ => Task.FromResult(Hub));
        var target = new InMemorySiteStore();
        target.SeedExistingList("SAR_Settings");
        target.SeedExistingList("SAR_StudentLogs");
        await target.AddItemsAsync("SAR_Settings", [Row(("Title", "Old"), ("SwpLetThreshold", 1L)), Row(("Title", "Old2"))]);
        await target.AddItemsAsync("SAR_StudentLogs", [Row(("Student ID", "KEEP"))]);
        await V4SetupBackupService.RestoreSetupAsync(target, "StudentReporting", ex.Json);
        var settings = await target.GetItemsAsync("SAR_Settings");
        Assert.Single(settings);
        Assert.Equal("Settings", settings[0]["Title"]);
        Assert.Single(await target.GetItemsAsync("SAR_StudentLogs"));
    }

    [Fact]
    public void Guardrails_RejectV32Database_AndSameSourceAndTarget()
    {
        Assert.NotNull(V4SetupBackupService.TargetProblem("ElectrotechnologyReports"));
        Assert.NotNull(V4SetupBackupService.TargetProblem("electrotechnologyreports"));
        Assert.Null(V4SetupBackupService.TargetProblem("StudentReporting"));
        Assert.NotNull(V4SetupBackupService.CopyProblem("ElectrotechnologyReports", "StudentReporting"));
        Assert.NotNull(V4SetupBackupService.CopyProblem("ElectrotechnologyHUB", "ElectrotechnologyReports"));
        Assert.NotNull(V4SetupBackupService.CopyProblem("StudentReporting", "studentreporting"));
        Assert.NotNull(V4SetupBackupService.CopyProblem("", "StudentReporting"));
        Assert.Null(V4SetupBackupService.CopyProblem("ElectrotechnologyHUB", "StudentReporting"));
    }

    [Fact]
    public async Task Restore_IntoV32Database_IsRefused()
    {
        var src = await SourceAsync();
        var ex = await V4SetupBackupService.ExportSetupAsync(src, "ElectrotechnologyHUB");
        var target = new InMemorySiteStore();
        await Assert.ThrowsAsync<InvalidOperationException>(() => V4SetupBackupService.RestoreSetupAsync(target, "ElectrotechnologyReports", ex.Json));
        Assert.Empty(await target.GetExistingTitlesAsync());
    }

    [Fact]
    public async Task Copy_Guardrails_ThrowBeforeAnyConnection()
    {
        var target = new V4SqlSettings { Database = "StudentReporting" };
        await Assert.ThrowsAsync<InvalidOperationException>(() => V4SetupBackupService.CopySetupFromDatabaseAsync(target, null, "StudentReporting"));
        await Assert.ThrowsAsync<InvalidOperationException>(() => V4SetupBackupService.CopySetupFromDatabaseAsync(target, null, "ElectrotechnologyReports"));
        await Assert.ThrowsAsync<InvalidOperationException>(() => V4SetupBackupService.CopySetupFromDatabaseAsync(new V4SqlSettings { Database = "ElectrotechnologyReports" }, null, "ElectrotechnologyHUB"));
    }

    [Fact]
    public async Task Restore_IgnoresNonSetupListsInCraftedFile()
    {
        var json = """
        { "schemaVersion": 1, "sourceDatabase": "X",
          "lists": [
            { "name": "SAR_Settings", "items": [ { "Title": "Settings", "SwpLetThreshold": 85 } ] },
            { "name": "SAR_StudentLogs", "items": [ { "Student ID": "S-INJECT" } ] },
            { "name": "SAR_LeaForms", "items": [ { "Title": "pdf" } ] },
            { "name": "SomethingElse", "items": [ { "a": 1 } ] }
          ],
          "assets": [ { "fileName": "student-letter.pdf", "contentBase64": "AAAA" }, { "fileName": "vu-logo.png", "contentBase64": "AAAA" } ] }
        """;
        var doc = V4SetupBackupService.Parse(json);
        Assert.Equal(["SAR_Settings"], doc.Lists.Select(l => l.Name));
        Assert.Equal(3, doc.RejectedLists.Count);
        Assert.Equal(["student-letter.pdf"], doc.RejectedAssets);
        var target = new InMemorySiteStore();
        var res = await V4SetupBackupService.RestoreSetupAsync(target, "StudentReporting", json);
        var titles = await target.GetExistingTitlesAsync();
        Assert.DoesNotContain("SAR_StudentLogs", titles);
        Assert.DoesNotContain("SomethingElse", titles);
        Assert.DoesNotContain("SAR_LeaForms", titles);
        Assert.Contains("Skipped 3", res.Summary);
    }

    [Fact]
    public void Parse_RejectsFilesThatAreNotSetupBackups()
    {
        Assert.Throws<InvalidOperationException>(() => V4SetupBackupService.Parse("not json"));
        Assert.Throws<InvalidOperationException>(() => V4SetupBackupService.Parse("""{ "schemaVersion": 2, "lists": [] }"""));
        Assert.Throws<InvalidOperationException>(() => V4SetupBackupService.Parse("""{ "schemaVersion": 1, "lists": [ { "name": "SAR_StudentLogs", "items": [] } ] }"""));
    }

    [Fact]
    public void DefaultFileName_UsesDate()
    {
        Assert.Equal("VUSR-V4-Setup-Backup-20261219.json", V4SetupBackupService.DefaultBackupFileName(new DateTime(2026, 12, 19)));
    }
}
