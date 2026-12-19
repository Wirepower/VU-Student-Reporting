using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace VUSR.SharePoint.App;

/// <summary>4.0.0 (Frank, 6 Dec 2026 3:04pm, 7th build): the Student Unit Report was cut off at the bottom of the scroll, with only the top line of the
/// Letter row showing and Close, Generate and both Email buttons missing.
/// ROOT CAUSE: the report is a Windows Forms window (Form) shown inside the Hub as a child. Windows limits the size of any Form window to the
/// "maximum track size", which is the size of the primary screen plus its frame (about 1920 x 1096 on a 1080 p screen), unless the form answers
/// WM_GETMINMAXINFO. The report is taller than that (about 1280 px at 100% scaling, more at 125% and above) and wider than the screen at 150%
/// and above, so Windows cut the form to the screen's height. The buttons were correctly placed and the scroll range was right, but the form
/// window itself ended about 1100 px down, so everything below it was never drawn.
/// FIX: the form answers WM_GETMINMAXINFO with no limit while it is shown inside the Hub, and its MaximumSize is set well above the report.</summary>
internal sealed partial class StudentUnitsForm
{
    /// <summary>Larger than any report (Windows child windows are limited to 32767).</summary>
    internal const int NoLimit = 32000;
    const int WmGetMinMaxInfo = 0x0024;

    [StructLayout(LayoutKind.Sequential)] struct MinMaxPoint { public int X, Y; }
    [StructLayout(LayoutKind.Sequential)]
    struct MinMaxInfo { public MinMaxPoint Reserved, MaxSize, MaxPosition, MinTrack, MaxTrack; }

    /// <summary>Called by the inline host: the form may be as big as the report needs, whatever the screen size.</summary>
    internal void RemoveSizeLimit() => MaximumSize = new Size(NoLimit, NoLimit);

    /// <summary>4.0.0 (6 Dec 2026 4:11pm, measured on FranksPC with probe 3): the form was still 1100 px tall when the host asked for 1251, with
    /// MaximumSize 32000 and SystemInformation.MaxWindowTrackSize 5780 x 1100. Windows Forms' own Form.SetBoundsCore cuts every form in the
    /// Normal state to SystemInformation.MaxWindowTrackSize, whatever MaximumSize or WM_GETMINMAXINFO say, so the Letter row (form y 1097) showed
    /// only its top 3 px and Generate, both Email buttons and Close (form y 1133 and below) were outside the form window. A child form inside the
    /// Hub has no such limit in Windows, so when Form cut the size, the requested size is applied to the window directly; Windows Forms then
    /// reads the real size back (WM_WINDOWPOSCHANGED, UpdateBounds).</summary>
    protected override void SetBoundsCore(int x, int y, int width, int height, BoundsSpecified specified)
    {
        base.SetBoundsCore(x, y, width, height, specified);
        if (TopLevel || !IsHandleCreated) return;
        var wantW = (specified & BoundsSpecified.Width) != 0 ? width : Width;
        var wantH = (specified & BoundsSpecified.Height) != 0 ? height : Height;
        if (Width >= wantW && Height >= wantH) return;
        SetWindowPos(Handle, IntPtr.Zero, 0, 0, Math.Max(Width, wantW), Math.Max(Height, wantH), SwpNoMove | SwpNoZOrder | SwpNoActivate);
    }

    const uint SwpNoMove = 0x0002, SwpNoZOrder = 0x0004, SwpNoActivate = 0x0010;
    [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr hWnd, IntPtr after, int x, int y, int cx, int cy, uint flags);

    protected override void WndProc(ref Message m)
    {
        base.WndProc(ref m);
        if (m.Msg == WmGetMinMaxInfo && !TopLevel && m.LParam != IntPtr.Zero)
        {
            var info = Marshal.PtrToStructure<MinMaxInfo>(m.LParam);
            if (info.MaxTrack.X < NoLimit) info.MaxTrack.X = NoLimit;
            if (info.MaxTrack.Y < NoLimit) info.MaxTrack.Y = NoLimit;
            if (info.MaxSize.X < NoLimit) info.MaxSize.X = NoLimit;
            if (info.MaxSize.Y < NoLimit) info.MaxSize.Y = NoLimit;
            Marshal.StructureToPtr(info, m.LParam, false);
        }
    }
}
