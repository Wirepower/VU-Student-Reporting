using System.Reflection;

namespace VUSR.SharePoint.Core;

/// <summary>7.0.0: Student Reporting is part of Electrotechnology Hub, so its version line (screens and the line under email signatures) is the
/// one Electrotechnology Hub version from Directory.Build.props (the assembly informational version, the same value AppInfo.Version reads).
/// Future versions follow automatically. The standalone 0.6-test18 version and its Check for Updates are removed.</summary>
public static class AppVersion
{
    /// <summary>The app version number, for example 7.0.0.</summary>
    public static string Number { get; } = Read();
    /// <summary>"Electrotechnology Hub 7.0.0".</summary>
    public static string Current => Product + " " + Number;
    /// <summary>The app name from Directory.Build.props (Product), the same name as AppInfo.Name.</summary>
    public static string Product { get; } = typeof(AppVersion).Assembly.GetCustomAttribute<AssemblyProductAttribute>()?.Product ?? "Electrotechnology Hub";

    static string Read()
    {
        var v = typeof(AppVersion).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion ?? "0.0.0";
        var plus = v.IndexOf('+'); return plus > 0 ? v[..plus] : v;
    }
}
