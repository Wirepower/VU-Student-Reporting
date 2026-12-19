using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>Inline Branding tab: preview, change, and restore the global VU logo.</summary>
internal sealed class BrandingPanel : UserControl
{
    private readonly AppSession _session;
    private readonly PictureBox _preview = new()
    {
        SizeMode = PictureBoxSizeMode.Zoom,
        BorderStyle = BorderStyle.FixedSingle,
        BackColor = Color.White,
        Width = 355,
        Height = 160
    };
    private readonly Label _source = new()
    {
        AutoSize = true,
        MaximumSize = new Size(680, 0),
        ForeColor = Color.FromArgb(40, 40, 80),
        Padding = new Padding(0, 6, 0, 6)
    };

    public BrandingPanel(AppSession session)
    {
        _session = session;
        Dock = DockStyle.Fill;
        BackColor = Color.White;
        Padding = new Padding(12);

        var intro = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(720, 0),
            Padding = new Padding(0, 0, 0, 8),
            Text = "This is the Victoria University logo shown on Teacher Home and Student Units. " +
                   "A replacement is stored once, globally, in SAR_Assets (or the local test-mode copy) " +
                   "and used for every teacher. The existing logo box size is kept — the image is scaled to fit. " +
                   "The LEA letter stamp and the email-signature banner are separate and are not changed here."
        };

        var change = UiTheme.PrimaryButton("Change logo...");
        change.Width = 160;
        change.Click += async (_, _) => await ChangeAsync();
        var restore = UiTheme.SecondaryButton("Restore default");
        restore.Width = 160;
        restore.Click += async (_, _) => await RestoreAsync();
        var buttons = SettingsLayout.ButtonRow(change, restore);
        buttons.Dock = DockStyle.None;
        buttons.AutoSize = true;

        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1 };
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.Controls.Add(intro, 0, 0);
        layout.Controls.Add(_preview, 0, 1);
        layout.Controls.Add(_source, 0, 2);
        layout.Controls.Add(buttons, 0, 3);
        Controls.Add(layout);
        Load += async (_, _) => await ReloadAsync();
    }

    public Task ReloadAsync() => ShowAsync();

    private async Task ChangeAsync()
    {
        using var dialog = new OpenFileDialog
        {
            Filter = "PNG or JPG|*.png;*.jpg;*.jpeg|PNG|*.png|JPEG|*.jpg;*.jpeg",
            Title = "Change logo"
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            var bytes = await File.ReadAllBytesAsync(dialog.FileName).ConfigureAwait(true);
            if (!VuLogo.TryValidateImage(bytes, dialog.FileName, out var error))
            {
                MessageBox.Show(this, error, "Change logo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            await VuLogo.SaveAsync(_session.Store, bytes, dialog.FileName).ConfigureAwait(true);
            await VuArtwork.RefreshAsync(_session.Store, _session.IsTestMode).ConfigureAwait(true);
            await ShowAsync().ConfigureAwait(true);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "Change logo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private async Task RestoreAsync()
    {
        try
        {
            await VuLogo.RestoreDefaultAsync(_session.Store).ConfigureAwait(true);
            await VuArtwork.RefreshAsync(_session.Store, _session.IsTestMode).ConfigureAwait(true);
            await ShowAsync().ConfigureAwait(true);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "Restore default", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private async Task ShowAsync()
    {
        var image = await VuLogo.LoadAsync(_session.Store, _session.IsTestMode).ConfigureAwait(true);
        var previous = _preview.Image;
        _preview.Image = VuArtwork.ToImage(image.Bytes);
        previous?.Dispose();
        _source.Text = "Current source: " + image.Source;
    }
}
