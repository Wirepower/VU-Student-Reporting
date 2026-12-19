using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>
/// Password dialog used at UL and for unit-tick overrides.
/// Layout is docked and AutoScale is off so 150% (PerMonitorV2) cannot slide the
/// label over the text box. The value returned is always the named text box,
/// captured when OK is chosen, then passed through <see cref="PasswordGate.FromDialog"/>.
/// </summary>
internal static class PasswordPrompt
{
    internal const string TextBoxName = "EnteredPassword";

    public static string? Ask(IWin32Window? owner, string title, string prompt)
    {
        using var form = CreateForm(title, prompt, out var txt);

        string? captured = null;
        void Capture() => captured = txt.Text;

        form.Shown += (_, _) =>
        {
            txt.BringToFront();
            txt.Focus();
            txt.Select(txt.TextLength, 0);
        };
        form.Activated += (_, _) =>
        {
            if (!txt.Focused)
                txt.Focus();
        };
        form.FormClosing += (_, _) =>
        {
            if (form.DialogResult == DialogResult.OK)
                Capture();
        };

        var ok = form.AcceptButton as Button;
        if (ok is not null)
        {
            ok.Click += (_, _) =>
            {
                Capture();
                form.DialogResult = DialogResult.OK;
            };
        }

        var result = owner is null ? form.ShowDialog() : form.ShowDialog(owner);
        var raw = captured ?? (result == DialogResult.OK ? txt.Text : null);
        return PasswordGate.FromDialog(result == DialogResult.OK, raw);
    }

    /// <summary>Builds the dialog. Exposed so a Windows test can inspect layout without showing it.</summary>
    internal static Form CreateForm(string title, string prompt, out TextBox txt)
    {
        var form = new Form();
        form.SuspendLayout();
        form.Text = title;
        form.StartPosition = FormStartPosition.CenterParent;
        form.FormBorderStyle = FormBorderStyle.FixedDialog;
        form.MaximizeBox = false;
        form.MinimizeBox = false;
        form.ShowInTaskbar = false;
        AppIcon.Apply(form);   // 19 Dec 2026: V4 app icon
        // ApplicationConfiguration.Initialize already opted into PerMonitorV2.
        // Windows Forms autoscale stays off: a second scaling pass at 150% could overlap the label with the text box so keystrokes never
        // land in the box we later read. SrDpi scales the prompt from its 100% layout (4.0.0).
        form.AutoScaleMode = AutoScaleMode.None;
        form.Font = new Font("Segoe UI", 9F, FontStyle.Regular, GraphicsUnit.Point);
        form.BackColor = SystemColors.GradientActiveCaption;
        form.Padding = new Padding(12);
        form.ClientSize = new Size(440, 180);

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            Padding = new Padding(4)
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var lbl = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(400, 0),
            Text = prompt,
            TabStop = false,
            Margin = new Padding(0, 0, 0, 8)
        };

        txt = new TextBox
        {
            Name = TextBoxName,
            Dock = DockStyle.Top,
            UseSystemPasswordChar = true,
            Multiline = false,
            AcceptsReturn = false,
            AcceptsTab = false,
            TabIndex = 0,
            Margin = new Padding(0, 0, 0, 12)
        };
        txt.MinimumSize = new Size(300, 32);
        txt.Height = 32;

        var buttons = new FlowLayoutPanel
        {
            AutoSize = true,
            FlowDirection = FlowDirection.RightToLeft,
            Dock = DockStyle.Fill,
            WrapContents = false,
            Margin = Padding.Empty,
            TabIndex = 1
        };
        var cancel = new Button
        {
            Text = "Cancel",
            AutoSize = true,
            TabIndex = 2,
            DialogResult = DialogResult.Cancel,
            Margin = new Padding(8, 0, 0, 0)
        };
        var ok = new Button
        {
            Text = "OK",
            AutoSize = true,
            TabIndex = 1,
            DialogResult = DialogResult.OK,
            Margin = Padding.Empty
        };
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(ok);

        layout.Controls.Add(lbl, 0, 0);
        layout.Controls.Add(txt, 0, 1);
        layout.Controls.Add(buttons, 0, 2);
        form.Controls.Add(layout);
        form.AcceptButton = ok;
        form.CancelButton = cancel;


        form.ResumeLayout(false);
        form.PerformLayout();
        SrDpi.Manage(form);   // 4.0.0 (6 Dec 9:21am): the window, box and text grow with Windows scaling, also after a live change
        return form;
    }
}
