using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace VUSR.SharePoint.App;

/// <summary>14 Dec 2026 (fixes): a Windows Forms window (Form) shown inside the Hub as a child keeps the size the Hub gives it. Windows Forms'
/// Form.SetBoundsCore cuts every form in the Normal state to SystemInformation.MaxWindowTrackSize (measured 1100 px tall on a 1080p screen),
/// even a child form, so Settings, Student reporting, Settings stopped part way across and down the tab with an empty area beside and below
/// it. The same fix as the Student Unit Report (StudentUnitsMaxSize.cs, 6 Dec 2026): the requested size is applied to the child window directly,
/// and the window answers WM_GETMINMAXINFO with no limit while it is a child.</summary>
internal static class HostedFormSize
{
    const int NoLimit = 32000, WmGetMinMaxInfo = 0x0024;
    const uint SwpNoMove = 0x0002, SwpNoZOrder = 0x0004, SwpNoActivate = 0x0010;
    [StructLayout(LayoutKind.Sequential)] struct MinMaxPoint { public int X, Y; }
    [StructLayout(LayoutKind.Sequential)] struct MinMaxInfo { public MinMaxPoint Reserved, MaxSize, MaxPosition, MinTrack, MaxTrack; }
    [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr hWnd, IntPtr after, int x, int y, int cx, int cy, uint flags);

    /// <summary>Call after base.SetBoundsCore: when Windows Forms cut a child form's size, the requested size is applied to the window.</summary>
    public static void AfterSetBounds(Form f, int width, int height, BoundsSpecified specified)
    {
        if (f.TopLevel || !f.IsHandleCreated) return;
        var wantW = (specified & BoundsSpecified.Width) != 0 ? width : f.Width;
        var wantH = (specified & BoundsSpecified.Height) != 0 ? height : f.Height;
        if (f.Width >= wantW && f.Height >= wantH) return;
        SetWindowPos(f.Handle, IntPtr.Zero, 0, 0, Math.Max(f.Width, wantW), Math.Max(f.Height, wantH), SwpNoMove | SwpNoZOrder | SwpNoActivate);
    }

    /// <summary>Call after base.WndProc: no size limit while the form is a child window.</summary>
    public static void AfterWndProc(Form f, ref Message m)
    {
        if (m.Msg != WmGetMinMaxInfo || f.TopLevel || m.LParam == IntPtr.Zero) return;
        var info = Marshal.PtrToStructure<MinMaxInfo>(m.LParam);
        if (info.MaxTrack.X < NoLimit) info.MaxTrack.X = NoLimit;
        if (info.MaxTrack.Y < NoLimit) info.MaxTrack.Y = NoLimit;
        if (info.MaxSize.X < NoLimit) info.MaxSize.X = NoLimit;
        if (info.MaxSize.Y < NoLimit) info.MaxSize.Y = NoLimit;
        Marshal.StructureToPtr(info, m.LParam, false);
    }
}
