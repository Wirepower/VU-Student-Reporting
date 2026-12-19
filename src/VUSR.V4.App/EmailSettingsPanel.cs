using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>Inline Email Settings tab (Settings password only): per-install email delivery, routing addresses, optional CCs, and the global email signature.</summary>
internal sealed class EmailSettingsPanel : UserControl
{
    private readonly AppSession _session;
    private readonly TextBox _admin = SettingsLayout.Box();
    private readonly TextBox _adminCc = SettingsLayout.Box();
    private readonly TextBox _apptrain = SettingsLayout.Box();
    private readonly TextBox _apptrainCc = SettingsLayout.Box();
    private readonly TextBox _trades = SettingsLayout.Box();
    private readonly TextBox _tradesCc = SettingsLayout.Box();
    private readonly RadioButton _modeImage = new() { Text = "Image (default, banner at the bottom of app emails)", AutoSize = true };
    private readonly RadioButton _modeOutlook = new() { Text = "Electrotechnology Hub global signature (Settings › Email › Email signatures)", AutoSize = true };
    private readonly RadioButton _modeNone = new() { Text = "None (Outlook adds its default signature when a draft is opened)", AutoSize = true };
    private readonly Label _outlookStatus = new() { AutoSize = true, MaximumSize = new Size(640, 0), ForeColor = Color.FromArgb(40, 40, 80), Padding = new Padding(0, 4, 0, 4) };
    private readonly HtmlPreviewControl _preview = new();
    private readonly CheckBox _confirmBulk = new()
    {
        AutoSize = true,
        Text = "Ask before sending more than one email",
        Checked = true
    };
    private readonly RadioButton _deliveryGenerate = new() { Text = "Generate email — open as Outlook draft (default)", AutoSize = true, Checked = true };
    private readonly RadioButton _deliverySendAuto = new() { Text = "Send automatically (opt-in for this PC only)", AutoSize = true };
    private readonly Label _deliveryNote = new() { AutoSize = true, MaximumSize = new Size(720, 0), Padding = new Padding(0, 2, 0, 6) };
    private string? _outlookHtml;
    private string? _outlookName;
    private bool _loading = true;

    public event EventHandler? SignatureChanged;

    public EmailSettingsPanel(AppSession session)
    {
        _session = session;
        Dock = DockStyle.Fill;
        BackColor = Color.White;
        Padding = new Padding(12);

        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3 };
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        var intro = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(720, 0),
            Padding = new Padding(0, 0, 0, 8),
            Text = "Routing addresses are used for notice emails. Optional CC lists are semicolon-separated. " +
                   "The email signature is global — the same for every teacher — and is stored centrally " +
                   "(SAR_Assets / SAR_Settings, or the local test-mode copy). Only one signature is ever appended. " +
                   "Email delivery (Generate or Send automatically) is stored only on this Windows user and PC, not in SharePoint."
        };

        var grid = new TableLayoutPanel { AutoSize = true, ColumnCount = 3, Dock = DockStyle.Top, Padding = new Padding(0, 4, 0, 8) };
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        grid.Controls.Add(new Label { Text = "", AutoSize = true }, 0, 0);
        grid.Controls.Add(new Label { Text = "Send to", AutoSize = true, Padding = new Padding(0, 0, 0, 2) }, 1, 0);
        grid.Controls.Add(new Label { Text = "CC (optional, semicolons)", AutoSize = true, Padding = new Padding(0, 0, 0, 2) }, 2, 0);
        AddRoute(grid, 1, "Admin", _admin, _adminCc);
        AddRoute(grid, 2, "Apptrain", _apptrain, _apptrainCc);
        AddRoute(grid, 3, "Trades", _trades, _tradesCc);

        var save = UiTheme.PrimaryButton("Save addresses");
        save.Width = 150;
        save.Click += async (_, _) => await SaveAddressesAsync(true);

        var top = new Panel { AutoSize = true, Dock = DockStyle.Top };
        var topLayout = new TableLayoutPanel { AutoSize = true, ColumnCount = 1, Dock = DockStyle.Top };
        topLayout.Controls.Add(intro);
        topLayout.Controls.Add(BuildDeliverySection());
        topLayout.Controls.Add(grid);
        topLayout.Controls.Add(new FlowLayoutPanel { AutoSize = true, Padding = new Padding(0, 0, 0, 8) }.Also(p => p.Controls.Add(save)));
        top.Controls.Add(topLayout);

        var signature = BuildSignatureSection();
        var previewHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(0, 6, 0, 0) };
        var previewLabel = new Label { Text = "Signature preview", AutoSize = true, Dock = DockStyle.Top, Padding = new Padding(0, 0, 0, 4) };
        previewHost.Controls.Add(_preview);
        previewHost.Controls.Add(previewLabel);

        layout.Controls.Add(top, 0, 0);
        layout.Controls.Add(signature, 0, 1);
        layout.Controls.Add(previewHost, 0, 2);
        Controls.Add(layout);
        _ = LoadAsync();
        // 4.0.0: re-read when the tab is shown again, so a delivery change in Settings, Email applies straight away.
        VisibleChanged += (_, _) => { if (Visible && !_loading) { _loading = true; try { LoadDelivery(); } finally { _loading = false; } } };
    }

    private Control BuildSignatureSection()
    {
        var box = new TableLayoutPanel { AutoSize = true, ColumnCount = 1, Dock = DockStyle.Top, Padding = new Padding(0, 4, 0, 4) };
        box.Controls.Add(UiTheme.Heading("Email signature"));
        box.Controls.Add(new Label
        {
            AutoSize = true,
            MaximumSize = new Size(720, 0),
            Padding = new Padding(0, 2, 0, 6),
            Text = "Choose one option. Image is the standard JPEG banner (width 90%, plus the version text). " +
                   "The Electrotechnology Hub global signature is the one set in Settings › Email › Email signatures (import it from Outlook there). " +
                   "None leaves Outlook’s default signature in place when a draft is opened (Display first). " +
                   "The app never appends two signatures."
        });
        _modeImage.CheckedChanged += (_, _) => { if (_modeImage.Checked && !_loading) _ = PersistModeAsync(); };
        _modeOutlook.CheckedChanged += (_, _) => { if (_modeOutlook.Checked && !_loading) _ = PersistModeAsync(); };
        _modeNone.CheckedChanged += (_, _) => { if (_modeNone.Checked && !_loading) _ = PersistModeAsync(); };
        box.Controls.Add(_modeImage);
        box.Controls.Add(_modeOutlook);
        box.Controls.Add(_modeNone);
        box.Controls.Add(_outlookStatus);

        var upload = UiTheme.SecondaryButton("Upload signature image (banner at the bottom of app emails)");
        upload.AutoSize = true;
        upload.Width = 420;
        upload.Click += async (_, _) => await UploadImageAsync();

        var buttons = new FlowLayoutPanel { AutoSize = true, WrapContents = true, Padding = new Padding(0, 6, 0, 0) };
        buttons.Controls.Add(upload);
        box.Controls.Add(buttons);
        return box;
    }

    private Control BuildDeliverySection()
    {
        var box = new TableLayoutPanel { AutoSize = true, ColumnCount = 1, Dock = DockStyle.Top, Padding = new Padding(0, 0, 0, 10) };
        box.Controls.Add(UiTheme.Heading("Email delivery (this PC only)"));
        box.Controls.Add(_deliveryNote);
        _deliveryGenerate.CheckedChanged += (_, _) => { if (!_loading && _deliveryGenerate.Checked) PersistDelivery(); };
        _deliverySendAuto.CheckedChanged += (_, _) => { if (!_loading && _deliverySendAuto.Checked) PersistDelivery(); };
        _confirmBulk.CheckedChanged += (_, _) => { if (!_loading) PersistDelivery(); };
        box.Controls.Add(_deliveryGenerate);
        box.Controls.Add(_deliverySendAuto);
        box.Controls.Add(_confirmBulk);
        return box;
    }

    private void LoadDelivery()
    {
        _session.ReloadInstallSettings();
        var install = _session.Install;
        var isAuto = EmailDeliveryOptions.IsSendAutomatically(install.EmailDelivery);
        _deliverySendAuto.Checked = isAuto;
        _deliveryGenerate.Checked = !isAuto;
        _confirmBulk.Checked = install.ConfirmBulkSend;
        _confirmBulk.Visible = isAuto;
        _deliveryNote.Text = "Stored only on this Windows user and PC. Default is Generate email (opens each email as an Outlook draft so you can review before sending).";
    }

    private void PersistDelivery()
    {
        _session.Install.EmailDelivery = _deliverySendAuto.Checked ? EmailDeliveryOptions.SendAutomatically : EmailDeliveryOptions.Generate;
        _session.Install.ConfirmBulkSend = _confirmBulk.Checked;
        _confirmBulk.Visible = _deliverySendAuto.Checked;
        _session.SaveInstallSettings();
    }

    public async Task SaveAsync()
    {
        PersistDelivery();
        await SaveAddressesAsync(false);
        await PersistModeAsync(showMessage: false);
    }

    public async Task RefreshPreviewAsync()
    {
        try
        {
            var choice = await CurrentChoiceAsync();
            _preview.SetHtml(EmailSignature.PreviewDocument(
                "Sample — global signature",
                "Hi Alex Example,<br><br>This is how the chosen global signature appears at the bottom of app emails.",
                choice));
        }
        catch
        {
            _preview.SetHtml("<html><body>The signature preview could not be loaded.</body></html>");
        }
    }

    private async Task LoadAsync()
    {
        try
        {
            var addresses = await EmailDirectory.LoadAddressesAsync(_session.Store);
            var choice = await EmailSignature.LoadChoiceAsync(_session.Store, _session.Settings, AppVersion.Current);
            _loading = true;
            LoadDelivery();
            _admin.Text = addresses.Admin;
            _adminCc.Text = addresses.AdminCc;
            _apptrain.Text = addresses.Apptrain;
            _apptrainCc.Text = addresses.ApptrainCc;
            _trades.Text = addresses.Trades;
            _tradesCc.Text = addresses.TradesCc;
            _outlookHtml = choice.OutlookHtml;
            _outlookName = choice.OutlookName;
            ApplyMode(choice.Mode);
            UpdateOutlookStatus();
        }
        catch
        {
            ApplyMode(EmailSignatureMode.None);
        }
        finally
        {
            _loading = false;
        }
        await RefreshPreviewAsync();
    }

    private void ApplyMode(EmailSignatureMode mode)
    {
        _modeImage.Checked = mode == EmailSignatureMode.Image;
        _modeOutlook.Checked = mode == EmailSignatureMode.Outlook;
        _modeNone.Checked = mode == EmailSignatureMode.None;
        if (!_modeImage.Checked && !_modeOutlook.Checked && !_modeNone.Checked)
            _modeNone.Checked = true;
    }

    private EmailSignatureMode SelectedMode =>
        _modeOutlook.Checked ? EmailSignatureMode.Outlook :
        _modeNone.Checked ? EmailSignatureMode.None :
        EmailSignatureMode.Image;

    private void UpdateOutlookStatus()
    {
        _outlookStatus.Text = string.IsNullOrWhiteSpace(_outlookHtml)
            ? "The Electrotechnology Hub global signature is empty. Set it in Settings › Email › Email signatures."
            : "Uses the Electrotechnology Hub global signature (Settings › Email › Email signatures).";
    }

    private async Task<EmailSignatureChoice> CurrentChoiceAsync()
    {
        var loaded = await EmailSignature.LoadChoiceAsync(_session.Store, _session.Settings, AppVersion.Current);
        return new EmailSignatureChoice
        {
            Mode = SelectedMode,
            ImageBytes = loaded.ImageBytes,
            OutlookHtml = _outlookHtml ?? loaded.OutlookHtml,
            OutlookName = _outlookName ?? loaded.OutlookName,
            VersionText = AppVersion.Current
        };
    }

    private async Task PersistModeAsync(bool showMessage = false)
    {
        if (_loading) return;
        if (SelectedMode == EmailSignatureMode.Outlook && string.IsNullOrWhiteSpace(_outlookHtml))
        {
            MessageBox.Show(this,
                "Set the Electrotechnology Hub global signature first (Settings › Email › Email signatures), or choose Image or None.",
                "Email signature", MessageBoxButtons.OK, MessageBoxIcon.Information);
            _loading = true;
            try { _modeImage.Checked = true; }
            finally { _loading = false; }
            return;
        }
        try
        {
            await EmailSignature.SaveChoiceAsync(
                _session.Store, _session.Settings, SelectedMode, _outlookName, outlookHtml: null); // 7.0.0: the signature itself is the Timetable's
            _session.SaveSettings();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "The signature setting could not be saved: " + LeaLog.Sanitize(ex.Message),
                "Email signature", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        await RefreshPreviewAsync();
        SignatureChanged?.Invoke(this, EventArgs.Empty);
        if (showMessage)
            MessageBox.Show(this, "The email signature setting was saved.", "Email signature", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private async Task SaveAddressesAsync(bool showMessage)
    {
        if (!EmailAddressList.TryValidate(_adminCc.Text, out var error) ||
            !EmailAddressList.TryValidate(_apptrainCc.Text, out error) ||
            !EmailAddressList.TryValidate(_tradesCc.Text, out error))
        {
            MessageBox.Show(this, error, "Email Settings", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        try
        {
            await Upsert("Admin", _admin.Text, _adminCc.Text);
            await Upsert("Apptrain", _apptrain.Text, _apptrainCc.Text);
            await Upsert("Trades", _trades.Text, _tradesCc.Text);
            if (showMessage)
                MessageBox.Show(this, "Email addresses were saved.", "Email Settings", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "The addresses could not be saved: " + LeaLog.Sanitize(ex.Message),
                "Email Settings", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private Task Upsert(string sendTo, string address, string cc) => EmailDirectory.SaveRouteAsync(_session.Store, sendTo, address, cc);   // 13 Dec 2026 (fix 4): shared with Settings, Email, Email routing addresses

    private async Task UploadImageAsync()
    {
        using var dialog = new OpenFileDialog
        {
            Filter = "Image files|*.jpg;*.jpeg;*.png;*.gif;*.bmp|All files|*.*",
            Title = "Select a signature image (banner at the bottom of app emails)"
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        var ext = Path.GetExtension(dialog.FileName);
        if (string.IsNullOrWhiteSpace(ext)) ext = ".jpg";
        try
        {
            var bytes = await File.ReadAllBytesAsync(dialog.FileName);
            var fileName = SharePointSchema.SignatureFilePrefix + ext;
            await _session.Store.SaveLibraryFileAsync(SharePointSchema.AssetsLibrary, fileName, bytes);
            _loading = true;
            try { _modeImage.Checked = true; }
            finally { _loading = false; }
            await PersistModeAsync();
            MessageBox.Show(this, "The signature image was stored as " + fileName + " in SAR_Assets (used for every teacher).",
                "Email signature", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "Email signature", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private static void AddRoute(TableLayoutPanel grid, int row, string label, TextBox address, TextBox cc)
    {
        grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        grid.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Padding = new Padding(0, 6, 8, 0) }, 0, row);
        address.Margin = new Padding(0, 2, 8, 2);
        cc.Margin = new Padding(0, 2, 0, 2);
        grid.Controls.Add(address, 1, row);
        grid.Controls.Add(cc, 2, row);
    }

    private static string Text(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) && value is not null ? value.ToString()?.Trim() ?? "" : "";
}

internal static class ControlExtensions
{
    public static T Also<T>(this T control, Action<T> configure) where T : Control
    {
        configure(control);
        return control;
    }
}
