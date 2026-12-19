using VUSR.SharePoint.Core;
using Xunit;

namespace VUSR.V4.Tests;

public sealed class AccessControlTests
{
    [Fact]
    public void PasswordHasher_UsesUniqueSaltsAndVerifiesCorrectly()
    {
        var h1 = PasswordHasher.Hash("TestPass#2026");
        var h2 = PasswordHasher.Hash("TestPass#2026");

        Assert.NotEqual(h1.SaltBase64, h2.SaltBase64);
        Assert.NotEqual(h1.HashBase64, h2.HashBase64);
        Assert.Equal(PasswordHasher.DefaultIterations, h1.Iterations);

        Assert.True(PasswordHasher.Verify("TestPass#2026", h1.SaltBase64, h1.HashBase64, h1.Iterations));
        Assert.True(PasswordHasher.Verify("TestPass#2026", h2.SaltBase64, h2.HashBase64, h2.Iterations));
        Assert.False(PasswordHasher.Verify("WrongPass", h1.SaltBase64, h1.HashBase64, h1.Iterations));
        Assert.False(PasswordHasher.Verify("", h1.SaltBase64, h1.HashBase64, h1.Iterations));
        Assert.False(PasswordHasher.Verify(null, h1.SaltBase64, h1.HashBase64, h1.Iterations));
    }

    [Fact]
    public void PasswordHasher_RejectsTamperedSaltOrInvalidIterations()
    {
        var h = PasswordHasher.Hash("MySecret99");
        Assert.False(PasswordHasher.Verify("MySecret99", "not-valid-base64!!!", h.HashBase64, h.Iterations));
        Assert.False(PasswordHasher.Verify("MySecret99", h.SaltBase64, h.HashBase64, 500));
        Assert.False(PasswordHasher.Verify("MySecret99", h.SaltBase64, h.HashBase64, 5_000_000));
    }

    [Fact]
    public async Task AccessPasswordStore_CrudAndMultiPasswordAuthentication()
    {
        var store = new InMemorySiteStore();

        var admin = await AccessPasswordStore.AddAsync(store, "Frank Admin", AccessLevel.FullAdmin, "AdminPass!1");
        var teacher = await AccessPasswordStore.AddAsync(store, "Alex Teacher", AccessLevel.AuthorisedTeacher, "TeachPass!2");

        var loaded = await AccessPasswordStore.LoadAsync(store);
        Assert.Equal(2, loaded.Count);

        // Verify stored hashes are never plain text
        Assert.DoesNotContain("AdminPass!1", admin.HashBase64);
        Assert.DoesNotContain("TeachPass!2", teacher.HashBase64);

        var adminSession = await AccessPasswordStore.AuthenticateAsync(store, "AdminPass!1", () => "FallbackOnly");
        Assert.NotNull(adminSession);
        Assert.Equal(AccessLevel.FullAdmin, adminSession!.Level);
        Assert.Equal("Frank Admin", adminSession.DisplayName);
        Assert.False(adminSession.IsMasterFallback);

        var teacherSession = await AccessPasswordStore.AuthenticateAsync(store, "TeachPass!2", () => "FallbackOnly");
        Assert.NotNull(teacherSession);
        Assert.Equal(AccessLevel.AuthorisedTeacher, teacherSession!.Level);
        Assert.Equal("Alex Teacher", teacherSession.DisplayName);
        Assert.False(teacherSession.IsMasterFallback);

        // Rename without changing password
        await AccessPasswordStore.UpdateAsync(store, teacher.Id, "Alex Renamed", AccessLevel.AuthorisedTeacher, null);
        var renamedSession = await AccessPasswordStore.AuthenticateAsync(store, "TeachPass!2", () => "FallbackOnly");
        Assert.NotNull(renamedSession);
        Assert.Equal("Alex Renamed", renamedSession!.DisplayName);

        // Change password and promote to Full Admin
        await AccessPasswordStore.UpdateAsync(store, teacher.Id, "Alex Renamed", AccessLevel.FullAdmin, "NewAdmin!3");
        Assert.Null(await AccessPasswordStore.AuthenticateAsync(store, "TeachPass!2", () => "FallbackOnly"));
        var promoted = await AccessPasswordStore.AuthenticateAsync(store, "NewAdmin!3", () => "FallbackOnly");
        Assert.NotNull(promoted);
        Assert.Equal(AccessLevel.FullAdmin, promoted!.Level);

        // Delete
        await AccessPasswordStore.DeleteAsync(store, admin.Id);
        Assert.Null(await AccessPasswordStore.AuthenticateAsync(store, "AdminPass!1", () => "FallbackOnly"));
        Assert.Single(await AccessPasswordStore.LoadAsync(store));
    }

    [Fact]
    public async Task BuiltInMasterFallback_WorksWhenOfflineOrEmptyStore()
    {
        // Null store (simulates SQL not yet connected on first launch)
        var session = await AccessPasswordStore.AuthenticateAsync(null, "MasterRecovery!99", () => "MasterRecovery!99");
        Assert.NotNull(session);
        Assert.Equal(AccessLevel.FullAdmin, session!.Level);
        Assert.True(session.IsMasterFallback);
        Assert.True(session.CanOpenSettings);

        // Built-in embedded V3.2 Settings fallback exists in this build
        Assert.True(AdminEmbeddedPasswords.HasSettingsDefault);
        var embeddedSession = await AccessPasswordStore.AuthenticateAsync(null, AdminEmbeddedPasswords.SettingsDefault);
        Assert.NotNull(embeddedSession);
        Assert.Equal(AccessLevel.FullAdmin, embeddedSession!.Level);
        Assert.True(embeddedSession.IsMasterFallback);

        // Wrong password still rejected
        Assert.Null(await AccessPasswordStore.AuthenticateAsync(null, "DefinitelyWrong123"));
    }

    [Fact]
    public void NormalTeacher_HasNoSettingsNoImportsNoTicksNoAtsNoVisibleLogin()
    {
        var normal = AccessSession.Normal;

        Assert.Equal(AccessLevel.NormalTeacher, normal.Level);
        Assert.False(normal.IsLoggedIn);
        Assert.False(normal.CanOpenSettings);
        Assert.False(normal.CanManagePasswords);
        Assert.False(normal.CanImportDatabase);
        Assert.False(normal.CanEditStudentUnits);
        Assert.False(normal.CanUseAuthorityToSit);
        Assert.False(normal.CanEmailProfilingCorrespondence);
        Assert.False(normal.ShowLoginButtonOnMainPage);
        Assert.False(normal.ShowImportsOnMainPage);
        Assert.False(normal.ShowLogoutControl);
        Assert.Equal("", normal.StatusIndicator);

        var auth = normal.BuildAtsAuthority();
        Assert.False(auth.Authorised);
        Assert.False(UnitTickRules.CanChange(auth));
    }

    [Fact]
    public void AuthorisedTeacher_UnlocksUnitsAndAts_WithoutSettingsOrImports()
    {
        var teacher = new AccessSession(AccessLevel.AuthorisedTeacher, "Sam Teacher", false);

        Assert.True(teacher.IsLoggedIn);
        Assert.False(teacher.CanOpenSettings);
        Assert.False(teacher.CanManagePasswords);
        Assert.False(teacher.CanImportDatabase);
        Assert.True(teacher.CanEditStudentUnits);
        Assert.True(teacher.CanUseAuthorityToSit);
        Assert.True(teacher.CanEmailProfilingCorrespondence);
        Assert.False(teacher.ShowLoginButtonOnMainPage);
        Assert.False(teacher.ShowImportsOnMainPage);
        Assert.True(teacher.ShowLogoutControl);
        Assert.Equal("Authorised (Sam Teacher)", teacher.StatusIndicator);

        var extra = new[] { new AtsSigner("j@vu.edu.au", "Jordan Staff", "j@vu.edu.au") };
        var auth = teacher.BuildAtsAuthority(extra);
        Assert.True(auth.Authorised);
        Assert.True(auth.CanPickAny);
        Assert.True(UnitTickRules.CanChange(auth));
        // 19 Dec 2026: the signed-in login name is no longer added; only the authorised signers passed in are offered.
        Assert.Single(auth.Choices());
        Assert.Equal("Jordan Staff", auth.Choices()[0].Name);
    }

    [Fact]
    public void FullAdmin_UnlocksEverything_StillHidesMainPageLoginAndImports()
    {
        var admin = new AccessSession(AccessLevel.FullAdmin, "Frank Offer", false);

        Assert.True(admin.IsLoggedIn);
        Assert.True(admin.CanOpenSettings);
        Assert.True(admin.CanManagePasswords);
        Assert.True(admin.CanImportDatabase);
        Assert.True(admin.CanEditStudentUnits);
        Assert.True(admin.CanUseAuthorityToSit);
        Assert.True(admin.CanEmailProfilingCorrespondence);
        Assert.False(admin.ShowLoginButtonOnMainPage);
        Assert.False(admin.ShowImportsOnMainPage);
        Assert.True(admin.ShowLogoutControl);
        Assert.Equal("Admin mode (Frank Offer)", admin.StatusIndicator);

        var auth = admin.BuildAtsAuthority();
        Assert.True(auth.Authorised);
        Assert.True(UnitTickRules.CanChange(auth));
    }

    [Theory]
    [InlineData("", AccessLevel.FullAdmin, "ValidPass1")]
    [InlineData("Name", AccessLevel.NormalTeacher, "ValidPass1")]
    [InlineData("Name", AccessLevel.FullAdmin, "123")]
    [InlineData("Name", AccessLevel.FullAdmin, "")]
    public async Task AccessPasswordStore_RejectsInvalidAddInputs(string name, AccessLevel level, string password)
    {
        var store = new InMemorySiteStore();
        await Assert.ThrowsAsync<ArgumentException>(() =>
            AccessPasswordStore.AddAsync(store, name, level, password));
    }
}
