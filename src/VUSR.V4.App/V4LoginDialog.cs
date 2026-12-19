using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>
/// Hidden access dialog opened only via Ctrl+Shift+L or double-clicking the version number (v4.0.0).
/// Authenticates against salted PBKDF2-SHA256 entries in ElectrotechnologyHUB (SAR_AccessPasswords),
/// with V3.2's existing Settings password kept as the built-in Full Admin master fallback.
/// </summary>
internal sealed class V4LoginDialog : Form
{
    private readonly ISiteStore? _store;
    private readonly TextBox _password = new()
    {
        Width = 300,
        UseSystemPasswordChar = true,
        BorderStyle = BorderStyle.FixedSingle
    };
    private readonly Label _error = new()
    {
        AutoSize = true,
        MaximumSize = new Size(340, 0),
        ForeColor = Color.Firebrick,
        Visible = false
    };
    private readonly Button _ok = UiTheme.PrimaryButton("Unlock");
    private readonly Button _cancel = UiTheme.SecondaryButton("Cancel");

    public AccessSession? AuthenticatedSession { get; private set; }

    public V4LoginDialog(ISiteStore? store)
    {
        _store = store;
        UiTheme.ApplyFormDefaults(this);
        Text = "Authorised Access";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterParent;
        ClientSize = new Size(380, 175);
        BackColor = Color.White;

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            Padding = new Padding(18, 16, 18, 12),
            AutoSize = false
        };

        layout.Controls.Add(new Label
        {
            Text = "Enter an authorised password to unlock elevated access for this session:",
            AutoSize = true,
            MaximumSize = new Size(340, 0),
            Padding = new Padding(0, 0, 0, 8)
        });
        layout.Controls.Add(_password);
        layout.Controls.Add(_error);

        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            AutoSize = true,
            FlowDirection = FlowDirection.RightToLeft,
            Padding = new Padding(18, 6, 18, 14)
        };
        _ok.Width = 96;
        _cancel.Width = 90;
        _ok.Click += async (_, _) => await TryUnlockAsync();
        _cancel.Click += (_, _) => { DialogResult = DialogResult.Cancel; Close(); };
        buttons.Controls.Add(_cancel);
        buttons.Controls.Add(_ok);

        AcceptButton = _ok;
        CancelButton = _cancel;

        Controls.Add(layout);
        Controls.Add(buttons);
        Shown += (_, _) => _password.Focus();
    }

    private async Task TryUnlockAsync()
    {
        var entered = _password.Text;
        if (string.IsNullOrEmpty(entered))
        {
            ShowError("Please enter a password.");
            return;
        }

        _ok.Enabled = false;
        _password.Enabled = false;
        _error.Visible = false;
        try
        {
            var session = await AccessPasswordStore.AuthenticateAsync(_store, entered).ConfigureAwait(true);
            if (session is null)
            {
                ShowError("Password not recognised. Please try again.");
                _password.SelectAll();
                _password.Focus();
                return;
            }

            AuthenticatedSession = session;
            DialogResult = DialogResult.OK;
            Close();
        }
        catch (Exception ex)
        {
            ShowError("Could not verify password: " + LeaLog.Sanitize(ex.Message));
        }
        finally
        {
            if (!IsDisposed)
            {
                _ok.Enabled = true;
                _password.Enabled = true;
            }
        }
    }

    private void ShowError(string msg)
    {
        _error.Text = msg;
        _error.Visible = true;
    }
}
