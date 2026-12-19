using System.Drawing;
using System.Windows.Forms;

namespace VUSR.SharePoint.App;

/// <summary>VU navy-blue look, aligned with the current teacher app colours.</summary>
internal static class UiTheme
{
    public static readonly Color Accent = Color.FromArgb(0, 84, 147);
    public static readonly Color AccentHover = Color.FromArgb(0, 104, 180);
    public static readonly Color Surface = Color.FromArgb(246, 247, 249);
    public static readonly Color GridLine = Color.FromArgb(225, 228, 232);
    public static readonly Color TestBanner = Color.FromArgb(255, 236, 179);
    public static readonly Color TestBannerText = Color.FromArgb(90, 60, 0);
    public static readonly Color Ready = Color.FromArgb(25, 120, 60);
    public static readonly Color Warn = Color.FromArgb(150, 90, 0);
    public static readonly Color Error = Color.FromArgb(160, 30, 30);

    public static readonly Font BodyFont = new("Segoe UI", 9f, FontStyle.Regular);
    public static readonly Font HeaderFont = new("Segoe UI Semibold", 14f, FontStyle.Regular);
    public static readonly Font BannerFont = new("Segoe UI Semibold", 10f, FontStyle.Regular);
    public static readonly Font TitleFont = new("Segoe UI Semibold", 16f, FontStyle.Regular);

    public static void ApplyFormDefaults(Form form)
    {
        // 4.0.0 (Frank 6 Dec 9:19am, 9:21am): SrDpi scales the dialog and everything in it with the screen's scaling, Windows Forms does not.
        form.AutoScaleMode = AutoScaleMode.None;
        form.Font = BodyFont;
        form.BackColor = Surface;
        form.StartPosition = FormStartPosition.CenterScreen;
        SrDpi.Manage(form);
        AppIcon.Apply(form);   // 19 Dec 2026: V4 app icon in the title bar / taskbar
        // 4.0.0 review 6 Dec: Minimize and Maximize are no longer switched back on here. They are on by default, and the small fixed
        // dialogs that turn them off before calling this (Last report date, Date of unemployment, prompts) kept a Maximise button.
    }


    public static void FitToWorkingArea(Form form)
    {
        // 4.0.0: Student Units is hosted inside the Student Reporting page (TopLevel false).
        // Left/Top are parent coordinates, WorkingArea is screen coordinates, so moving the
        // child to the working area takes it off the host and leaves a blank panel.
        if (!form.TopLevel) return;
        if (form.WindowState != FormWindowState.Normal) return;
        var wa = Screen.FromControl(form).WorkingArea;
        if (form.MinimumSize.Width > wa.Width || form.MinimumSize.Height > wa.Height)
            form.MinimumSize = new Size(Math.Min(form.MinimumSize.Width, wa.Width), Math.Min(form.MinimumSize.Height, wa.Height));
        if (form.Width > wa.Width || form.Height > wa.Height)
        {
            form.AutoScroll = true;
            form.Size = new Size(Math.Min(form.Width, wa.Width), Math.Min(form.Height, wa.Height));
        }
        if (form.Right > wa.Right) form.Left = Math.Max(wa.Left, wa.Right - form.Width);
        if (form.Bottom > wa.Bottom) form.Top = Math.Max(wa.Top, wa.Bottom - form.Height);
        if (form.Left < wa.Left) form.Left = wa.Left;
        if (form.Top < wa.Top) form.Top = wa.Top;
    }

    /// <summary>4.0.0 (Frank 23 Nov 2:40pm, mockups approved 2:52pm): Student Reporting and Student Units use the Hub look. The old blue
    /// background becomes the Hub surface, every button is flat, the main action keeps the accent colour, and nothing moves or changes size.</summary>
    public static void HubRestyle(Control root, params Control[] primary)
    {
        if (root.BackColor == SystemColors.GradientActiveCaption) root.BackColor = Surface;
        foreach (Control c in root.Controls)
        {
            switch (c)
            {
                case Button b when Array.IndexOf(primary, b) >= 0:
                    b.FlatStyle = FlatStyle.Flat; b.BackColor = Accent; b.ForeColor = Color.White;
                    b.FlatAppearance.BorderColor = Accent; b.FlatAppearance.MouseOverBackColor = AccentHover; b.UseVisualStyleBackColor = false;
                    break;
                case Button b:
                    b.FlatStyle = FlatStyle.Flat; b.BackColor = Color.White; b.ForeColor = Accent;
                    b.FlatAppearance.BorderColor = Accent; b.FlatAppearance.MouseOverBackColor = Color.FromArgb(220, 232, 245); b.UseVisualStyleBackColor = false;
                    break;
                case Label or CheckBox or RadioButton or FlowLayoutPanel or TableLayoutPanel or Panel or GroupBox when c.BackColor == SystemColors.GradientActiveCaption:
                    c.BackColor = Surface;
                    break;
            }
            if (c is not DataGridView && c.HasChildren) HubRestyle(c, primary);
        }
    }

    public static Button PrimaryButton(string text)
    {
        var button = new Button
        {
            Text = text,
            AutoSize = false,
            Height = 32,
            FlatStyle = FlatStyle.Flat,
            BackColor = Accent,
            ForeColor = Color.White,
            Font = BodyFont,
            Cursor = Cursors.Hand,
            Padding = new Padding(8, 0, 8, 0)
        };
        button.FlatAppearance.BorderColor = Accent;
        button.FlatAppearance.MouseOverBackColor = AccentHover;
        return button;
    }

    public static Button SecondaryButton(string text)
    {
        var button = new Button
        {
            Text = text,
            AutoSize = false,
            Height = 32,
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.White,
            ForeColor = Accent,
            Font = BodyFont,
            Cursor = Cursors.Hand,
            Padding = new Padding(8, 0, 8, 0)
        };
        button.FlatAppearance.BorderColor = Accent;
        button.FlatAppearance.MouseOverBackColor = Color.FromArgb(220, 232, 245);
        return button;
    }

    public static Label Heading(string text) => new()
    {
        Text = text,
        AutoSize = true,
        Font = HeaderFont,
        ForeColor = Accent
    };
}
