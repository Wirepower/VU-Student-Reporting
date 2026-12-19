using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Windows.Forms;
using VUSR.SharePoint.Core;
using ComDataObject = System.Runtime.InteropServices.ComTypes.IDataObject;

namespace VUSR.SharePoint.App;

/// <summary>EHA-57 (5 Dec 2026 build): the dashed drop area on Import StudentOne Reports. Takes files from a folder (FileDrop), from
/// Outlook desktop and browsers (FileGroupDescriptorW + FileContents, saved to a local folder first) and new Outlook (either).</summary>
internal sealed class ImportDropArea : Panel
{
    private readonly Label _big = new() { AutoSize = false, Dock = DockStyle.Top, Height = 26, TextAlign = ContentAlignment.MiddleCenter, Font = new Font("Segoe UI", 11f, FontStyle.Bold), ForeColor = Color.FromArgb(0x0F, 0x4C, 0x8A), UseMnemonic = false };
    private readonly Label _small = new() { AutoSize = false, Dock = DockStyle.Top, Height = 22, TextAlign = ContentAlignment.MiddleCenter, Font = new Font("Segoe UI", 9f), ForeColor = Color.FromArgb(0x4A, 0x5A, 0x70), UseMnemonic = false };
    private readonly Label _arrow = new() { AutoSize = false, Dock = DockStyle.Top, Height = 34, TextAlign = ContentAlignment.BottomCenter, Text = "⇩", Font = new Font("Segoe UI", 16f), ForeColor = Color.FromArgb(0x0F, 0x6C, 0xBD) };
    private bool _hover;
    private readonly Func<IReadOnlyList<ImportDrop.Dropped>, Task> _onDrop;
    private readonly Action<string> _log;

    public ImportDropArea(Func<IReadOnlyList<ImportDrop.Dropped>, Task> onDrop, Action<string> log)
    {
        _onDrop = onDrop; _log = log;
        Name = "ImportDropArea"; AccessibleName = ImportDrop.Title; AccessibleRole = AccessibleRole.Grouping;
        AllowDrop = true; Dock = DockStyle.Top; Height = 120; Padding = new Padding(12, 12, 12, 12); DoubleBuffered = true;
        BackColor = Color.FromArgb(0xF3, 0xF8, 0xFD);
        Controls.Add(_small); Controls.Add(_big); Controls.Add(_arrow);
        foreach (Control c in Controls) { c.AllowDrop = true; c.BackColor = Color.Transparent; Forward(c); }
        Idle();
        DragEnter += OnDragEnter; DragOver += OnDragEnter; DragLeave += (_, _) => Idle(); DragDrop += OnDragDrop;
        Resize += (_, _) => Invalidate();
    }

    private void Forward(Control c) { c.DragEnter += (_, e) => OnDragEnter(this, e); c.DragOver += (_, e) => OnDragEnter(this, e); c.DragLeave += (_, _) => Idle(); c.DragDrop += (_, e) => OnDragDrop(this, e); }

    private void Idle() { _hover = false; _big.Text = ImportDrop.Title; _small.Text = ImportDrop.Formats; BackColor = Color.FromArgb(0xF3, 0xF8, 0xFD); Invalidate(); }

    private void OnDragEnter(object? sender, DragEventArgs e)
    {
        if (e.Data is null || !(e.Data.GetDataPresent(DataFormats.FileDrop) || e.Data.GetDataPresent("FileGroupDescriptorW") || e.Data.GetDataPresent("FileGroupDescriptor"))) { e.Effect = DragDropEffects.None; return; }
        e.Effect = DragDropEffects.Copy;
        if (_hover) return;
        _hover = true; _big.Text = ImportDrop.Release;
        _small.Text = Names(e.Data) is { Count: > 0 } n ? string.Join(", ", n) : ImportDrop.Formats;
        BackColor = Color.FromArgb(0xDE, 0xEC, 0xF9); Invalidate();
    }

    private static List<string> Names(System.Windows.Forms.IDataObject d)
    {
        try
        {
            if (d.GetData(DataFormats.FileDrop) is string[] f) return f.Select(Path.GetFileName).OfType<string>().ToList();
            if (d.GetData("FileGroupDescriptorW") is MemoryStream ms) return ImportDrop.DescriptorNames(ms.ToArray()).ToList();
        }
        catch (Exception ignoredEx) { VUSR.SharePoint.Core.SrIgnored.Note("StudentReporting", "Handled and carried on (ImportDropArea.cs line 56)", ignoredEx); }
        return [];
    }

    private async void OnDragDrop(object? sender, DragEventArgs e)
    {
        Idle();
        try
        {
            var files = Read(e.Data);
            if (files.Count == 0) { _log("Nothing to import was found in what was dropped. Save the attachment to a folder first, then drop it from there."); return; }
            await _onDrop(files);
        }
        catch (Exception ex) { _log("Error: the drop could not be read. " + LeaLog.Sanitize(ex.Message)); }
    }

    /// <summary>Files from the drop: paths for FileDrop (Explorer, new Outlook), or attachments saved from FileContents (Outlook desktop,
    /// Outlook on the web in a browser).</summary>
    internal List<ImportDrop.Dropped> Read(System.Windows.Forms.IDataObject? d)
    {
        var list = new List<ImportDrop.Dropped>();
        if (d is null) return list;
        if (d.GetData(DataFormats.FileDrop) is string[] paths && paths.Length > 0)
        {
            foreach (var p in paths)
            {
                if (Directory.Exists(p)) { _log($"Skipped: {Path.GetFileName(p)}. A folder was dropped. Drop the files inside it instead."); continue; }
                var fromOutlook = p.Contains(@"\INetCache\", StringComparison.OrdinalIgnoreCase) || p.Contains(@"\Olk\", StringComparison.OrdinalIgnoreCase) || p.Contains("Outlook", StringComparison.OrdinalIgnoreCase);
                list.Add(new(p, fromOutlook ? "Outlook" : "a folder"));
            }
            return list;
        }
        if (d.GetData("FileGroupDescriptorW") is MemoryStream desc)
        {
            var names = ImportDrop.DescriptorNames(desc.ToArray());
            var folder = ImportDrop.SaveFolder(Path.Combine(Path.GetTempPath(), "Electrotechnology Hub"), DateTime.Now);
            Directory.CreateDirectory(folder);
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (var i = 0; i < names.Count; i++)
            {
                var bytes = Contents(d, i);
                if (bytes is null) { _log($"Skipped: {names[i]}. The attachment could not be read from the email. Save it to a folder, then drop it from there."); continue; }
                var path = Path.Combine(folder, ImportDrop.UniqueName(names[i], used));
                File.WriteAllBytes(path, bytes);
                list.Add(new(path, "Outlook"));
            }
        }
        return list;
    }

    /// <summary>The bytes of one FileContents item (lindex = i), as an HGLOBAL or an IStream.</summary>
    private static byte[]? Contents(System.Windows.Forms.IDataObject d, int index)
    {
        if (d is not ComDataObject com)
            return index == 0 && d.GetData("FileContents") is MemoryStream m0 ? m0.ToArray() : null;
        var fmt = new FORMATETC { cfFormat = (short)DataFormats.GetFormat("FileContents").Id, dwAspect = DVASPECT.DVASPECT_CONTENT, lindex = index, ptd = IntPtr.Zero, tymed = TYMED.TYMED_ISTREAM | TYMED.TYMED_HGLOBAL };
        try
        {
            com.GetData(ref fmt, out var medium);
            try
            {
                if (medium.tymed == TYMED.TYMED_ISTREAM)
                {
                    var stream = (IStream)Marshal.GetObjectForIUnknown(medium.unionmember);
                    try
                    {
                        using var ms = new MemoryStream(); var buf = new byte[81920]; var read = Marshal.AllocCoTaskMem(4);
                        try { while (true) { stream.Read(buf, buf.Length, read); var n = Marshal.ReadInt32(read); if (n <= 0) break; ms.Write(buf, 0, n); } }
                        finally { Marshal.FreeCoTaskMem(read); }
                        return ms.ToArray();
                    }
                    finally { Marshal.ReleaseComObject(stream); }
                }
                if (medium.tymed == TYMED.TYMED_HGLOBAL)
                {
                    var size = (int)GlobalSize(medium.unionmember); var ptr = GlobalLock(medium.unionmember);
                    try { var b = new byte[size]; Marshal.Copy(ptr, b, 0, size); return b; }
                    finally { GlobalUnlock(medium.unionmember); }
                }
                return null;
            }
            finally { ReleaseStgMedium(ref medium); }
        }
        catch (COMException) { return null; }
    }

    [DllImport("kernel32.dll")] private static extern IntPtr GlobalLock(IntPtr h);
    [DllImport("kernel32.dll")] private static extern bool GlobalUnlock(IntPtr h);
    [DllImport("kernel32.dll")] private static extern UIntPtr GlobalSize(IntPtr h);
    [DllImport("ole32.dll")] private static extern void ReleaseStgMedium(ref STGMEDIUM m);

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        using var pen = new Pen(Color.FromArgb(0x7F, 0xA8, 0xD6), 2f) { DashStyle = _hover ? DashStyle.Solid : DashStyle.Dash };
        var r = ClientRectangle; r.Inflate(-2, -2);
        using var path = new GraphicsPath(); const int rad = 8;
        path.AddArc(r.X, r.Y, rad, rad, 180, 90); path.AddArc(r.Right - rad, r.Y, rad, rad, 270, 90); path.AddArc(r.Right - rad, r.Bottom - rad, rad, rad, 0, 90); path.AddArc(r.X, r.Bottom - rad, rad, rad, 90, 90); path.CloseFigure();
        e.Graphics.SmoothingMode = SmoothingMode.AntiAlias; e.Graphics.DrawPath(pen, path);
    }
}
