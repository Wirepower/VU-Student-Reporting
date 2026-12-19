using Xunit;

namespace VUSR.V4.Tests;

/// <summary>19 Dec 2026 (Frank: address box and Authorized Teacher dropdown too far right on Check Students Units).</summary>
public sealed class UnitsAlignmentTests
{
    static string Src(string name)
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !Directory.Exists(Path.Combine(dir.FullName, "src", "VUSR.V4.App"))) dir = dir.Parent;
        return File.ReadAllText(Path.Combine(dir!.FullName, "src", "VUSR.V4.App", name));
    }

    [Fact]
    public void AddressBox_And_AuthorizedTeacherRow_AreCentredAfterSpread()
    {
        var layout = Src("StudentUnitsLayout.cs");
        Assert.Contains("internal void AlignAddressAndTeacher()", layout);
        Assert.Contains("_address.Left = Math.Max(0, (page - _address.Width) / 2);", layout);
        Assert.Contains("_teachers.Left = left + lw + gap;", layout);
        var inline = Src("StudentUnitsInline.cs");
        Assert.Contains("_form.AlignAddressAndTeacher();", inline);
        Assert.Contains("!_form.IsAddressOrTeacherControl(c)", inline);
    }
}
