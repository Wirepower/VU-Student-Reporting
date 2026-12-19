using VUSR.SharePoint.Core;
using Xunit;

namespace VUSR.V4.Tests;

/// <summary>V4 update (19 Dec 2026): Cert III teachers from Electrotechnology Hub (dbo.HubItems), merged with V4's own SAR_TeacherList rows.
/// All names and emails here are fictional.</summary>
public sealed class HubTeachersTests
{
    static string Hub(string id, string name, string extra = "") =>
        "{\"id\":\"" + id + "\",\"name\":\"" + name + "\"" + (extra.Length > 0 ? "," + extra : "") + "}";

    static Dictionary<string, object?> Row(params (string Key, object? Value)[] kv)
    {
        var d = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        foreach (var (k, v) in kv) d[k] = v;
        return d;
    }

    static string T(IReadOnlyDictionary<string, object?> r, string k) => HubTeachers.Text(r, k);

    [Fact]
    public void Parse_ActiveCertIiiTeacher_MapsToSarTeacherListFields()
    {
        var r = HubTeachers.ParseTeacher("row-1", Hub("g-1", "Sample Teacher A", "\"email\":\"teachera@example.edu\",\"eNumber\":\"E1001\",\"department\":\"Electrotechnology\",\"position\":\"Teacher\""));
        Assert.NotNull(r);
        Assert.Equal("Sample Teacher A", T(r!, "Title"));
        Assert.Equal("Sample Teacher A", T(r!, "Teacher_Full_Name"));
        Assert.Equal("teachera@example.edu", T(r!, "Email"));
        Assert.Equal("E1001", T(r!, "E_Number"));
        Assert.Equal("Electrotechnology", T(r!, "Department"));
        Assert.Equal("Teacher", T(r!, "Position"));
        Assert.Equal("Certificate III", T(r!, "Highest_Certificate_Taught"));
        Assert.Equal("hub:g-1", T(r!, "ID"));
    }

    [Fact]
    public void Parse_InactiveDeletedOrLnd_AreLeftOut()
    {
        Assert.Null(HubTeachers.ParseTeacher("1", Hub("a", "Inactive One", "\"isActive\":false")));
        Assert.Null(HubTeachers.ParseTeacher("2", Hub("b", "Deleted One", "\"isDeleted\":true")));
        Assert.Null(HubTeachers.ParseTeacher("3", Hub("c", "Lnd One", "\"isLnd\":true")));
        Assert.NotNull(HubTeachers.ParseTeacher("4", Hub("d", "Active One", "\"isActive\":true,\"isDeleted\":false,\"isLnd\":false")));
    }

    [Fact]
    public void Parse_CertFlags_AndHighestCertificate()
    {
        // certIII omitted defaults to true
        Assert.NotNull(HubTeachers.ParseTeacher("1", Hub("a", "Default Cert")));
        // Cert II only
        Assert.Null(HubTeachers.ParseTeacher("2", Hub("b", "Cert Two Only", "\"certIII\":false,\"certII\":true")));
        // neither certificate
        Assert.Null(HubTeachers.ParseTeacher("3", Hub("c", "No Cert", "\"certIII\":false")));
        // highest certificate says Certificate III even if the Cert III tick is off
        var h = HubTeachers.ParseTeacher("4", Hub("d", "Highest Three", "\"certIII\":false,\"highestCertificateTaught\":\"Certificate III\""));
        Assert.NotNull(h);
        // a Cert III teacher whose highest certificate is higher is still a Cert III teacher and shows in the Cert III dropdown
        var higher = HubTeachers.ParseTeacher("5", Hub("e", "Higher Cert", "\"certIII\":true,\"highestCertificateTaught\":\"Diploma\""));
        Assert.NotNull(higher);
        Assert.Equal("Certificate III", T(higher!, "Highest_Certificate_Taught"));
        Assert.Equal("Diploma", T(higher!, "Hub_Highest_Certificate_Taught"));
    }

    [Fact]
    public void Parse_EmailFallsBackToUpn_AndBadJsonIsIgnored()
    {
        var r = HubTeachers.ParseTeacher("1", Hub("a", "Upn Teacher", "\"upn\":\"upn.teacher@example.edu\""));
        Assert.Equal("upn.teacher@example.edu", T(r!, "Email"));
        var both = HubTeachers.ParseTeacher("2", Hub("b", "Both", "\"email\":\"mail@example.edu\",\"upn\":\"upn@example.edu\""));
        Assert.Equal("mail@example.edu", T(both!, "Email"));
        var noAt = HubTeachers.ParseTeacher("3", Hub("c", "No At", "\"upn\":\"plainname\""));
        Assert.Equal("", T(noAt!, "Email"));
        Assert.Null(HubTeachers.ParseTeacher("4", "{not json"));
        // property names are read whatever the casing
        Assert.NotNull(HubTeachers.ParseTeacher("5", "{\"Name\":\"Pascal Case\",\"IsActive\":true}"));
    }

    [Fact]
    public void ParseAll_SortsByName()
    {
        var all = HubTeachers.ParseAll([("1", Hub("1", "Zed Teacher")), ("2", Hub("2", "Amy Teacher")), ("3", Hub("3", "Gone", "\"isLnd\":true"))]);
        Assert.Equal(["Amy Teacher", "Zed Teacher"], all.Select(r => T(r, "Teacher_Full_Name")).ToArray());
    }

    [Fact]
    public void Merge_HubBase_WithV4OverridesByNameOrENumber()
    {
        var hub = HubTeachers.ParseAll([
            ("1", Hub("h1", "Sample Teacher A", "\"email\":\"a@example.edu\",\"eNumber\":\"E1\"")),
            ("2", Hub("h2", "Sample Teacher B", "\"email\":\"b@example.edu\",\"eNumber\":\"E2\"")),
            ("3", Hub("h3", "Sample Teacher C", "\"email\":\"c@example.edu\"")),
        ]);
        var v4 = new List<IReadOnlyDictionary<string, object?>>
        {
            Row(("ID", "5"), ("Title", "sample teacher a"), ("Email", "a.new@example.edu")),          // matched by name: V4 wins
            Row(("ID", "6"), ("Teacher_Full_Name", "Renamed B"), ("E_Number", "e2")),                  // matched by E-number
            Row(("ID", "7"), ("Title", "Custom Teacher"), ("Email", "custom@example.edu")),           // V4 only
        };
        var merged = HubTeachers.Merge(hub, v4);
        Assert.Equal(4, merged.Count);
        var a = merged.Single(r => T(r, "Teacher_Full_Name") == "sample teacher a");
        Assert.Equal("a.new@example.edu", T(a, "Email"));
        Assert.Equal("5", T(a, "ID"));
        Assert.Equal("E1", T(a, "E_Number"));   // blank V4 field keeps the Hub value
        Assert.Equal(HubTeachers.SourceHubEdited, T(a, HubTeachers.SourceField));
        var b = merged.Single(r => T(r, "Teacher_Full_Name") == "Renamed B");
        Assert.Equal("b@example.edu", T(b, "Email"));
        Assert.Equal("6", T(b, "ID"));
        var c = merged.Single(r => T(r, "Teacher_Full_Name") == "Sample Teacher C");
        Assert.Equal("hub:h3", T(c, "ID"));
        Assert.Equal(HubTeachers.SourceHub, T(c, HubTeachers.SourceField));
        var custom = merged.Single(r => T(r, "Teacher_Full_Name") == "Custom Teacher");
        Assert.Equal(HubTeachers.SourceV4, T(custom, HubTeachers.SourceField));
        Assert.Equal("Certificate III", T(custom, "Highest_Certificate_Taught"));   // older V4 rows without the field still count as Cert III
    }

    [Fact]
    public void NameOf_FallsBackBetweenTitleAndFullName()
    {
        Assert.Equal("Only Title", HubTeachers.NameOf(Row(("Title", "Only Title"))));
        Assert.Equal("Only Full", HubTeachers.NameOf(Row(("Teacher_Full_Name", "Only Full"), ("Title", ""))));
        Assert.Equal("Full", HubTeachers.NameOf(Row(("Teacher_Full_Name", "Full"), ("Title", "Title"))));
    }

    [Fact]
    public void AddTeacher_WritesAllFourFields()
    {
        var f = HubTeachers.NewTeacherFields(" New Teacher ", " new@example.edu ");
        Assert.Equal("New Teacher", f["Title"]);
        Assert.Equal("New Teacher", f["Teacher_Full_Name"]);
        Assert.Equal("new@example.edu", f["Email"]);
        Assert.Equal("Certificate III", f["Highest_Certificate_Taught"]);
    }

    static async Task<(InMemorySiteStore Inner, HubTeachersSiteStore Store)> SetupAsync()
    {
        var inner = new InMemorySiteStore();
        inner.SeedExistingList(SharePointSchema.TeacherList);
        var hub = HubTeachers.ParseAll([
            ("1", Hub("h1", "Sample Teacher A", "\"email\":\"a@example.edu\"")),
            ("2", Hub("h2", "Sample Teacher B", "\"email\":\"b@example.edu\"")),
        ]);
        await Task.Yield();
        return (inner, new HubTeachersSiteStore(inner, _ => Task.FromResult(hub)));
    }

    [Fact]
    public async Task Store_ReadsMergedList_AndDropdownShowsCertIiiTeachers()
    {
        var (_, store) = await SetupAsync();
        var rows = await store.GetItemsAsync(SharePointSchema.TeacherList);
        Assert.Equal(2, rows.Count);
        var dropdown = await EmailDirectory.LoadCertIiiTeachersAsync(store);
        Assert.Equal(["Sample Teacher A", "Sample Teacher B"], dropdown.Select(t => t.Name).ToArray());
    }

    [Fact]
    public async Task Store_AddEditRemove_NeverChangeHubRows_AndRemovedHubTeacherStaysHidden()
    {
        var (inner, store) = await SetupAsync();

        // Add teacher
        await store.AddItemsAsync(SharePointSchema.TeacherList, [HubTeachers.NewTeacherFields("Custom Teacher", "custom@example.edu")]);
        var rows = await store.GetItemsAsync(SharePointSchema.TeacherList);
        Assert.Equal(3, rows.Count);

        // Edit a Hub teacher: a V4 row is saved for it
        var b = rows.Single(r => T(r, "Teacher_Full_Name") == "Sample Teacher B");
        await store.UpdateItemFieldsAsync(SharePointSchema.TeacherList, T(b, "ID"), Row(("Title", "Sample Teacher B"), ("Teacher_Full_Name", "Sample Teacher B"), ("Email", "b2@example.edu")));
        rows = await store.GetItemsAsync(SharePointSchema.TeacherList);
        b = rows.Single(r => T(r, "Teacher_Full_Name") == "Sample Teacher B");
        Assert.Equal("b2@example.edu", T(b, "Email"));
        Assert.Equal(HubTeachers.SourceHubEdited, T(b, HubTeachers.SourceField));
        Assert.False(HubTeachers.IsHubId(T(b, "ID")));

        // Remove the edited Hub teacher: it stays hidden
        await store.DeleteItemsAsync(SharePointSchema.TeacherList, [T(b, "ID")]);
        rows = await store.GetItemsAsync(SharePointSchema.TeacherList);
        Assert.DoesNotContain(rows, r => T(r, "Teacher_Full_Name") == "Sample Teacher B");

        // Remove a Hub teacher that was never edited
        var a = rows.Single(r => T(r, "Teacher_Full_Name") == "Sample Teacher A");
        Assert.True(HubTeachers.IsHubId(T(a, "ID")));
        await store.DeleteItemsAsync(SharePointSchema.TeacherList, [T(a, "ID")]);
        rows = await store.GetItemsAsync(SharePointSchema.TeacherList);
        Assert.Equal(["Custom Teacher"], rows.Select(r => T(r, "Teacher_Full_Name")).ToArray());

        // Remove a V4-only teacher
        await store.DeleteItemsAsync(SharePointSchema.TeacherList, [T(rows[0], "ID")]);
        Assert.Empty(await store.GetItemsAsync(SharePointSchema.TeacherList));

        // everything was written to V4's own list only
        Assert.All(await inner.GetItemsAsync(SharePointSchema.TeacherList), r => Assert.False(HubTeachers.IsHubId(T(r, "ID"))));
    }

    [Fact]
    public async Task Store_CreatesTeacherListWhenMissing_AndOtherListsPassThrough()
    {
        var inner = new InMemorySiteStore();
        var hub = HubTeachers.ParseAll([("1", Hub("h1", "Sample Teacher A"))]);
        var store = new HubTeachersSiteStore(inner, _ => Task.FromResult(hub));
        Assert.Single(await store.GetItemsAsync(SharePointSchema.TeacherList));
        await store.AddItemsAsync(SharePointSchema.TeacherList, [HubTeachers.NewTeacherFields("Custom Teacher", "")]);
        Assert.Equal(2, (await store.GetItemsAsync(SharePointSchema.TeacherList)).Count);
        Assert.True(await store.ExistsAsync(SharePointSchema.TeacherList));
    }

    [Fact]
    public async Task Store_HubReadFailure_FallsBackToV4Rows()
    {
        var inner = new InMemorySiteStore();
        inner.SeedExistingList(SharePointSchema.TeacherList);
        await inner.AddItemsAsync(SharePointSchema.TeacherList, [HubTeachers.NewTeacherFields("Custom Teacher", "")]);
        var store = new HubTeachersSiteStore(inner, _ => throw new InvalidOperationException("no dbo.HubItems"));
        var rows = await store.GetItemsAsync(SharePointSchema.TeacherList);
        Assert.Single(rows);
    }

    [Fact]
    public async Task HubReader_UnreachableOrMissingTable_ReturnsEmptyWithoutThrowing()
    {
        var s = new V4SqlSettings { Server = "127.0.0.1", Port = 1, ConnectTimeout = 5 };
        var docs = await HubTeachers.ReadJsonAsync(s);
        Assert.Empty(docs);
        Assert.Contains("dbo.HubItems", HubTeachers.ReadSql);
        Assert.Contains("EntityType = 'Teacher'", HubTeachers.ReadSql);
        Assert.Contains("IsDeleted = 0", HubTeachers.ReadSql);
        Assert.StartsWith("SELECT", HubTeachers.ReadSql);
    }
}
