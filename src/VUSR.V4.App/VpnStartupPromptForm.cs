using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>19 Dec 2026 (Frank: "I want a prompt when opening the app 'Have you connected to the VPN' and if not please connect and click
/// continue otherwise exit"): shown before the main window, and before any SQL connection, when the saved SQL settings use the VU VPN.</summary>
internal sealed class VpnStartupPromptForm : Form
{
    internal const string PromptTitle = VpnStartupPrompt.PromptTitle;
    internal const string HeadingText = VpnStartupPrompt.HeadingText;
    internal const string BodyText = VpnStartupPrompt.BodyText;

    public VpnStartupPromptForm()
    {
        AppIcon.Apply(this);   // 19 Dec 2026: V4 app icon (this prompt shows in the taskbar)
        Text = PromptTitle;
        AutoScaleMode = AutoScaleMode.Dpi;
        AutoScaleDimensions = new SizeF(96F, 96F);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        StartPosition = FormStartPosition.CenterScreen;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = true;
        ClientSize = new Size(520, 230);
        BackColor = Color.White;
        Font = new Font("Segoe UI", 10F);

        var bar = new Panel { Dock = DockStyle.Top, Height = 8, BackColor = UiTheme.Accent };

        var heading = new Label
        {
            Text = HeadingText,
            Font = new Font("Segoe UI", 16F, FontStyle.Bold),
            ForeColor = UiTheme.Accent,
            AutoSize = false,
            TextAlign = ContentAlignment.MiddleCenter,
            Bounds = new Rectangle(20, 28, 480, 44)
        };
        var body = new Label
        {
            Text = BodyText,
            AutoSize = false,
            TextAlign = ContentAlignment.TopCenter,
            Bounds = new Rectangle(30, 82, 460, 64)
        };

        var cont = new Button
        {
            Text = "Continue",
            DialogResult = DialogResult.OK,
            FlatStyle = FlatStyle.Flat,
            BackColor = UiTheme.Accent,
            ForeColor = Color.White,
            Bounds = new Rectangle(160, 164, 130, 40)
        };
        cont.FlatAppearance.BorderColor = UiTheme.Accent;
        var exit = new Button
        {
            Text = "Exit",
            DialogResult = DialogResult.Cancel,
            FlatStyle = FlatStyle.Flat,
            BackColor = SystemColors.ButtonFace,
            Bounds = new Rectangle(300, 164, 110, 40)
        };

        Controls.AddRange([heading, body, cont, exit, bar]);
        AcceptButton = cont;
        CancelButton = exit;   // Esc and the X button both give DialogResult.Cancel
    }

    /// <summary>Loads the saved SQL settings and asks the VPN question when they use the VU VPN.</summary>
    internal static bool ConfirmBeforeStart()
    {
        var usesVpn = true;
        try { usesVpn = V4SqlSettings.Load().UsesVpn; } catch { usesVpn = true; }
        return VpnStartupPrompt.ShouldStart(usesVpn, () =>
        {
            using var prompt = new VpnStartupPromptForm();
            return prompt.ShowDialog() == DialogResult.OK;
        });
    }
}
