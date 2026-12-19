using System.Drawing;

namespace VUSR.SharePoint.App;

/// <summary>19 Dec 2026: Frank's chosen Option A app icon (VU monogram, attendance checklist, blue/gold envelope) for the window title bars
/// and taskbar. Loaded once from the embedded Assets\app-icon.ico; falls back to the exe's own icon if the resource cannot be read.</summary>
internal static class AppIcon
{
    internal const string ResourceName = "VUSR.V4.App.Assets.app-icon.ico";
    private static Icon? _icon;
    private static bool _loaded;

    public static Icon? Get()
    {
        if (_loaded) return _icon;
        _loaded = true;
        try
        {
            using var stream = typeof(AppIcon).Assembly.GetManifestResourceStream(ResourceName);
            if (stream is not null && stream.Length > 0)
            {
                using var copy = new MemoryStream();
                stream.CopyTo(copy);
                copy.Position = 0;
                _icon = new Icon(copy);
                return _icon;
            }
        }
        catch { /* fall through to the exe icon */ }
        try
        {
            var path = Environment.ProcessPath;
            if (!string.IsNullOrEmpty(path)) _icon = Icon.ExtractAssociatedIcon(path);
        }
        catch { _icon = null; }
        return _icon;
    }

    /// <summary>Gives a window the V4 icon (a private copy, so closing one window never disposes the shared icon).</summary>
    public static void Apply(Form form)
    {
        try
        {
            var icon = Get();
            if (icon is not null) form.Icon = (Icon)icon.Clone();
        }
        catch { /* keep the default icon */ }
    }
}
