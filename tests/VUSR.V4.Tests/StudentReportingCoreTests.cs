using VUSR.SharePoint.Core;
using Xunit;

namespace VUSR.V4.Tests;

public sealed class StudentReportingCoreTests
{
    [Fact]
    public void AppVersion_IsStandaloneV4()
    {
        Assert.Equal("4.0.0", AppVersion.Number);
        Assert.Equal("VU Student Reporting", AppVersion.Product);
        Assert.Equal("VU Student Reporting 4.0.0", AppVersion.Current);
    }

    [Fact]
    public void AppPaths_UsesV4LocalFolder()
    {
        Assert.Equal("VUStudentReporting-V4", AppPaths.FolderName);
        Assert.EndsWith("VUStudentReporting-V4", AppPaths.LocalRoot);
    }

    [Fact]
    public void EmailDelivery_DefaultsToGenerateDraft()
    {
        var install = new LocalInstallSettings();
        Assert.Equal(EmailDeliveryOptions.Generate, install.EmailDelivery);
        Assert.False(install.SendAutomatically);
    }

    [Fact]
    public void StudentUnitsSpread_KeepsUnitColumnsAlignedAndRespectsPageEdges()
    {
        // At design width (factor 1), left and right columns keep their exact design X
        Assert.Equal(1.0, StudentUnitsSpread.Factor(1415, 1.0), 3);
        Assert.True(StudentUnitsSpread.IsLeftColumn(StudentUnitsLayoutPlanner.LeftBoxX));
        Assert.True(StudentUnitsSpread.IsRightColumn(StudentUnitsLayoutPlanner.RightBoxX));

        // On a wider monitor (e.g. 1920px at 100%), left column stays anchored and right column shifts cleanly
        var factor = StudentUnitsSpread.Factor(1920, 1.0);
        Assert.True(factor > 1.0);

        var shift = StudentUnitsSpread.RightShift(1920, 1.0, factor, rightExtentPx: 1380, leftExtentPx: 680);
        Assert.True(shift > 0);
        Assert.True(1380 + shift <= 1920 - StudentUnitsSpread.ColumnGap);

        // All controls in the left column share their exact design left regardless of text width
        var shortLeft = StudentUnitsSpread.Left(StudentUnitsLayoutPlanner.LeftBoxX, 180, 1.0, factor, shift);
        var longLeft = StudentUnitsSpread.Left(StudentUnitsLayoutPlanner.LeftBoxX, 420, 1.0, factor, shift);
        Assert.Equal(shortLeft, longLeft);

        // All controls in the right column shift by the exact same delta regardless of text width
        var shortRight = StudentUnitsSpread.Left(StudentUnitsLayoutPlanner.RightBoxX, 180, 1.0, factor, shift);
        var longRight = StudentUnitsSpread.Left(StudentUnitsLayoutPlanner.RightBoxX, 420, 1.0, factor, shift);
        Assert.Equal(shortRight, longRight);
    }

    [Fact]
    public void LeaControls_HidesAtsAndProfilingForNormalTeacher_ShowsForAuthorised()
    {
        var readyState = new LeaUiState
        {
            AddressUnitsDone = true,
            LicensedEligible = true,
            GenerateReady = true,
            BlockedByProfiling = true,
            ShowBelow85Label = true,
            ShowBelow100Label = false
        };

        // Normal Teacher: no Authority to Sit, no Profiling Correspondence, still sees Below 85% notice
        var normalControls = LeaControls.For(readyState, authorised: false, letterOnly: false);
        Assert.False(normalControls.Generate);
        Assert.False(normalControls.ProfilingEmail);
        Assert.False(normalControls.Address);
        Assert.False(normalControls.Teacher);
        Assert.True(normalControls.Below85);

        // Authorised Teacher / Full Admin: sees Authority to Sit, Profiling Correspondence, Address & Teacher controls
        var authControls = LeaControls.For(readyState, authorised: true, letterOnly: false);
        Assert.True(authControls.Generate);
        Assert.True(authControls.ProfilingEmail);
        Assert.True(authControls.Address);
        Assert.True(authControls.Teacher);
        Assert.True(authControls.Below85);
    }

    [Fact]
    public void Qualifications_ResolvesUee30820AndNewerQualifications()
    {
        var uee = Qualifications.Uee30820;
        Assert.Equal("UEE30820", uee.Code);
        Assert.True(uee.Units.Count >= 20);

        var custom = new QualificationDefinition
        {
            Code = "UEE30826",
            Title = "Certificate III in Electrotechnology Electrician (2026)",
            Units = uee.Units
        };
        var list = new[] { uee, custom };

        Assert.Equal("UEE30826", Qualifications.Resolve("UEE30826 - Cert III", list).Qualification.Code);
        Assert.Equal("UEE30820", Qualifications.Resolve("UEE30820", list).Qualification.Code);
        Assert.Equal("UEE30820", Qualifications.Resolve("UNKNOWN", list).Qualification.Code);
    }
}
