using System.Drawing;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace VUSR.SharePoint.App;

/// <summary>14 Dec 2026 (fixes): painting constants for the Student Reporting page.</summary>
internal static class SrPaint
{
    /// <summary>WS_EX_COMPOSITED: a window and all its child windows paint bottom to top into one buffer (no flicker while many controls change).</summary>
    public const int WsExComposited = 0x02000000;
}

/// <summary>14 Dec 2026 (fixes): an open drop-down list is as wide as its longest item (at the current font), never narrower than the closed
/// list and never wider than the screen's working area.</summary>
internal static class SrComboWidth
{
    public static void OpenAsWideAsLongest(ComboBox list) => list.DropDown += (_, _) => Fit(list);

    static void Fit(ComboBox list)
    {
        if (list.IsDisposed) return;
        var flags = TextFormatFlags.Left | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine;
        var widest = 0;
        foreach (var item in list.Items)
            widest = Math.Max(widest, TextRenderer.MeasureText(list.GetItemText(item), list.Font, new Size(int.MaxValue, 0), flags).Width);
        var scroll = list.Items.Count > list.MaxDropDownItems ? SystemInformation.VerticalScrollBarWidth : 0;
        var cap = 0;
        try { cap = Screen.FromControl(list).WorkingArea.Width - 8; } catch (Exception e) when (e is ArgumentException or InvalidOperationException) { }
        var width = VUSR.SharePoint.Core.StudentDropWidth.Width(widest + scroll + 8, list.Width, cap);
        if (width > 0 && list.DropDownWidth != width) list.DropDownWidth = width;
    }
}

