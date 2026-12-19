using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>19 Dec 2026: Check for Updates in V4, the same flow as V3.2 (Main.vb CheckForUpdatesAsync):
/// - on startup, a silent check that only shows something when a newer release exists (or a mandatory one);
/// - the "Check for Updates" button in the top bar, which also says "Your application is up to date." when there is nothing new;
/// - a newer release asks "Do you want to download and launch this update now?"; Yes downloads the installer (V3.2 asset choice,
///   .msi first) to the temp folder, starts it and closes V4 so the update can finish;
/// - a mandatory release (min_required_tag / force_update in the GitHub release notes) starts the updater and closes V4.
/// Network, offline or firewall failures never crash or block startup: silent on startup, a short message on a manual check.</summary>
internal static class UpdateFlow
{
    static readonly GitHubUpdateChecker Checker = new();
    static bool _running;

    public static string CurrentVersion => AppVersion.Number;

    /// <summary>Startup check (V3.2: Await CheckForUpdatesAsync(showNoUpdateMessage:=False)).</summary>
    public static Task RunStartupCheckAsync(Form owner) => RunAsync(owner, showNoUpdateMessage: false);

    public static async Task RunAsync(Form owner, bool showNoUpdateMessage)
    {
        if (_running) return;
        _running = true;
        try
        {
            var result = await Checker.CheckAsync(CurrentVersion).ConfigureAwait(true);
            if (owner.IsDisposed) return;

            if (!result.IsSuccessful)
            {
                if (showNoUpdateMessage)
                    UpdateDialog.ShowMessage(owner, "Check for Updates",
                        "Could not check for updates." + Environment.NewLine + result.ErrorMessage, UpdateDialogKind.Warning);
                return;
            }

            if (result.IsMandatory)
            {
                UpdateDialog.ShowMessage(owner, "Mandatory Update Required",
                    "A mandatory application update is required." + Environment.NewLine +
                    "Please update now to continue using the application." + Environment.NewLine + Environment.NewLine +
                    "The updater will start now.", UpdateDialogKind.Warning);
                var launched = await DownloadAndLaunchAsync(owner, result).ConfigureAwait(true);
                if (owner.IsDisposed) return;
                if (launched.IsSuccessful)
                    UpdateDialog.ShowMessage(owner, "Update In Progress",
                        "Update launched successfully. The application will now close so the update can complete.", UpdateDialogKind.Info);
                else
                    UpdateDialog.ShowMessage(owner, "Mandatory Update Failed",
                        "Unable to launch the mandatory updater." + Environment.NewLine + launched.ErrorMessage + Environment.NewLine + Environment.NewLine +
                        "The application will now close to prevent running an out-of-date version.", UpdateDialogKind.Error);
                Application.Exit();
                return;
            }

            if (result.IsUpdateAvailable)
            {
                var latest = result.LatestRelease?.TagName ?? "";
                var yes = UpdateDialog.AskYesNo(owner, "Update Available",
                    $"A newer version is available ({latest}; you have v{CurrentVersion})." + Environment.NewLine +
                    "Do you want to download and launch this update now?");
                if (!yes || owner.IsDisposed) return;

                if (result.PreferredAsset is null)
                {
                    // Nothing to download: open the release page instead (same as V3.2's "no installer attached" case, without failing).
                    var open = UpdateDialog.AskYesNo(owner, "Update Available",
                        "No installer is attached to this release." + Environment.NewLine + "Open the GitHub releases page in your browser?");
                    if (open) OpenInBrowser(ReleasePage(result));
                    return;
                }

                var install = await DownloadAndLaunchAsync(owner, result).ConfigureAwait(true);
                if (owner.IsDisposed) return;
                if (install.IsSuccessful)
                {
                    UpdateDialog.ShowMessage(owner, "Update In Progress",
                        "Update launched successfully. The application will close so the update can complete.", UpdateDialogKind.Info);
                    Application.Exit();
                }
                else
                {
                    UpdateDialog.ShowMessage(owner, "Update Failed",
                        "The update could not be launched." + Environment.NewLine + install.ErrorMessage, UpdateDialogKind.Error);
                }
                return;
            }

            if (showNoUpdateMessage)
                UpdateDialog.ShowMessage(owner, "No Update Available", "Your application is up to date.", UpdateDialogKind.Info);
        }
        catch (Exception ex)
        {
            if (showNoUpdateMessage && !owner.IsDisposed)
                UpdateDialog.ShowMessage(owner, "Check for Updates",
                    "Could not check for updates." + Environment.NewLine + ex.Message, UpdateDialogKind.Warning);
        }
        finally
        {
            _running = false;
        }
    }

    static string ReleasePage(UpdateCheckResult r) =>
        string.IsNullOrWhiteSpace(r.LatestRelease?.HtmlUrl) ? GitHubUpdateChecker.ReleasesPageUrl : r.LatestRelease!.HtmlUrl;

    static async Task<UpdateDownloadResult> DownloadAndLaunchAsync(Form owner, UpdateCheckResult result)
    {
        UpdateDownloadResult download;
        using (var progress = new UpdateProgressForm(result.PreferredAsset?.Name ?? ""))
        {
            AppIcon.Apply(progress);
            progress.Show(owner);
            try
            {
                download = await Checker.DownloadAsync(result, progress: new Progress<int>(progress.SetPercent)).ConfigureAwait(true);
            }
            finally
            {
                progress.Close();
            }
        }
        if (!download.IsSuccessful) return download;
        try
        {
            var path = download.DownloadedFilePath;
            if (path.EndsWith(".zip", StringComparison.OrdinalIgnoreCase))
            {
                // A zip cannot install itself: show it in its folder so it can be extracted.
                Process.Start(new ProcessStartInfo("explorer.exe", $"/select,\"{path}\"") { UseShellExecute = true });
            }
            else
            {
                Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });   // .msi opens Windows Installer, as in V3.2
            }
            return download;
        }
        catch (Exception ex)
        {
            return UpdateDownloadResult.Failed(ex.Message);
        }
    }

    static void OpenInBrowser(string url)
    {
        try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); } catch { /* no browser */ }
    }
}

internal enum UpdateDialogKind { Info, Warning, Error }

/// <summary>Small message / Yes-No dialog for updates, with the V4 Option A icon in its title bar.</summary>
internal sealed class UpdateDialog : Form
{
    UpdateDialog(string title, string message, UpdateDialogKind kind, bool yesNo)
    {
        AppIcon.Apply(this);
        Text = title;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Dpi;
        BackColor = Color.White;
        Font = new Font("Segoe UI", 9.5F);

        var icon = new PictureBox
        {
            Image = SystemIcons.IconFor(kind).ToBitmap(),
            SizeMode = PictureBoxSizeMode.CenterImage,
            Location = new Point(16, 18),
            Size = new Size(36, 36)
        };
        var text = new Label
        {
            Text = message,
            AutoSize = true,
            MaximumSize = new Size(420, 0),
            Location = new Point(62, 20)
        };
        Controls.Add(icon);
        Controls.Add(text);

        var textSize = TextRenderer.MeasureText(message, Font, new Size(420, 0), TextFormatFlags.WordBreak);
        var contentBottom = Math.Max(icon.Bottom, text.Top + textSize.Height);
        var buttonTop = contentBottom + 20;

        Button Make(string caption, DialogResult result, bool primary)
        {
            var b = new Button
            {
                Text = caption,
                DialogResult = result,
                Size = new Size(96, 32),
                FlatStyle = FlatStyle.Flat,
                BackColor = primary ? UiTheme.Accent : Color.White,
                ForeColor = primary ? Color.White : UiTheme.Accent,
                Cursor = Cursors.Hand
            };
            b.FlatAppearance.BorderColor = UiTheme.Accent;
            return b;
        }

        int right = Math.Max(62 + Math.Max(textSize.Width, 260), 300) + 16;
        if (yesNo)
        {
            var no = Make("No", DialogResult.No, false);
            var yes = Make("Yes", DialogResult.Yes, true);
            no.Location = new Point(right - no.Width, buttonTop);
            yes.Location = new Point(no.Left - yes.Width - 8, buttonTop);
            Controls.Add(yes);
            Controls.Add(no);
            AcceptButton = yes;
            CancelButton = no;
        }
        else
        {
            var ok = Make("OK", DialogResult.OK, true);
            ok.Location = new Point(right - ok.Width, buttonTop);
            Controls.Add(ok);
            AcceptButton = ok;
            CancelButton = ok;
        }
        ClientSize = new Size(right, buttonTop + 32 + 16);
    }

    public static void ShowMessage(IWin32Window owner, string title, string message, UpdateDialogKind kind)
    {
        using var d = new UpdateDialog(title, message, kind, yesNo: false);
        d.ShowDialog(owner);
    }

    public static bool AskYesNo(IWin32Window owner, string title, string message)
    {
        using var d = new UpdateDialog(title, message, UpdateDialogKind.Info, yesNo: true);
        return d.ShowDialog(owner) == DialogResult.Yes;
    }
}

static class SystemIcons
{
    public static Icon IconFor(UpdateDialogKind kind) => kind switch
    {
        UpdateDialogKind.Warning => System.Drawing.SystemIcons.Warning,
        UpdateDialogKind.Error => System.Drawing.SystemIcons.Error,
        _ => System.Drawing.SystemIcons.Information
    };
}

/// <summary>Download progress while the update installer is fetched.</summary>
internal sealed class UpdateProgressForm : Form
{
    readonly ProgressBar _bar = new() { Location = new Point(16, 44), Size = new Size(380, 22), Minimum = 0, Maximum = 100 };
    readonly Label _pct = new() { Location = new Point(16, 72), AutoSize = true, Text = "0%" };

    public UpdateProgressForm(string assetName)
    {
        AppIcon.Apply(this);
        Text = "Downloading Update";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        ControlBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Dpi;
        BackColor = Color.White;
        Font = new Font("Segoe UI", 9.5F);
        ClientSize = new Size(412, 104);
        Controls.Add(new Label { Text = "Downloading " + assetName + " ...", Location = new Point(16, 14), AutoSize = true });
        Controls.Add(_bar);
        Controls.Add(_pct);
    }

    public void SetPercent(int p)
    {
        if (IsDisposed) return;
        _bar.Value = Math.Clamp(p, 0, 100);
        _pct.Text = _bar.Value + "%";
    }
}
