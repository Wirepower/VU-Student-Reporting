using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

public sealed class OwnerConsolePanel : UserControl
{
    private readonly AppSession _session;
    private readonly Label _status = new() { AutoSize = true, MaximumSize = new Size(700, 0), Padding = new Padding(0, 4, 0, 8) };
    private readonly Label _dropPath = new() { AutoSize = true, MaximumSize = new Size(700, 0), Padding = new Padding(0, 0, 0, 8) };
    private readonly ProgressBar _progress = new() { Height = 18, Dock = DockStyle.Top, Visible = false, Style = ProgressBarStyle.Continuous };
    private readonly TextBox _log = new()
    {
        Multiline = true,
        ReadOnly = true,
        ScrollBars = ScrollBars.Vertical,
        WordWrap = true,
        Font = new Font("Consolas", 9f),
        BorderStyle = BorderStyle.FixedSingle,
        Dock = DockStyle.Fill,
        BackColor = Color.White
    };
    private readonly Button _setup;
    private bool _busy;

    internal OwnerConsolePanel(AppSession session)
    {
        _session = session;
        AutoScroll = true;
        Dock = DockStyle.Fill;
        BackColor = Color.White;

        var header = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            ColumnCount = 1,
            Padding = new Padding(16, 16, 16, 8)
        };
        header.Controls.Add(UiTheme.Heading("Owner console"));
        header.Controls.Add(new Label
        {
            AutoSize = true,
            MaximumSize = new Size(700, 0),
            Padding = new Padding(0, 6, 0, 6),
            Text = "The Student Reporting lists and libraries are created by Electrotechnology Hub's one SharePoint set-up: " +
                   "Settings › Data connection › Check / set up SharePoint. This button only checks them and changes nothing."
        });
        header.Controls.Add(_status);
        header.Controls.Add(_dropPath);

        var buttons = new FlowLayoutPanel
        {
            AutoSize = true,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = true,
            Padding = new Padding(0, 4, 0, 8)
        };

        _setup = UiTheme.PrimaryButton("Check SharePoint (read only)");
        _setup.AutoSize = true;
        _setup.Width = 220;
        _setup.Click += async (_, _) => await RunSetupAsync();
        buttons.Controls.Add(_setup);

        var checkDrop = UiTheme.SecondaryButton("Check drop folder");
        checkDrop.AutoSize = true;
        checkDrop.Width = 170;
        checkDrop.Click += (_, _) => CheckDropFolder();
        buttons.Controls.Add(checkDrop);

        var importAgreements = UiTheme.SecondaryButton("Import Agreements file");
        importAgreements.AutoSize = true;
        importAgreements.Width = 200;
        importAgreements.Click += async (_, _) => await RunAgreementsImportAsync();
        var importUnits = UiTheme.SecondaryButton("Import Unit Report file");
        importUnits.AutoSize = true;
        importUnits.Width = 210;
        importUnits.Click += async (_, _) => await RunUnitsImportAsync();
        buttons.Controls.Add(importAgreements);
        buttons.Controls.Add(importUnits);

        var emailSettings = UiTheme.SecondaryButton("Email Settings");
        emailSettings.AutoSize = true;
        emailSettings.Width = 140;
        emailSettings.Click += async (_, _) => await OwnerEditors.ShowEmailSettingsAsync(this, _session);
        buttons.Controls.Add(emailSettings);
        header.Controls.Add(buttons);

        var next = new Label
        {
            AutoSize = true,
            ForeColor = Color.FromArgb(80, 80, 80),
            MaximumSize = new Size(700, 0),
            Padding = new Padding(0, 0, 0, 4),
            Text = "This Owner / Admin area is where an admin loads the two monthly files: Agreements Monitoring and the Unit Report. Those imports are not on the teacher screen. Email Settings can also be edited here. " +
                   "Email templates are in Settings › Student reporting › Email templates, and teachers in Setup › Teacher Management."
        };
        header.Controls.Add(next);

        var progressHost = new Panel { Dock = DockStyle.Top, Height = 22, Padding = new Padding(16, 0, 16, 4) };
        _progress.Dock = DockStyle.Fill;
        progressHost.Controls.Add(_progress);

        var logHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(16, 4, 16, 16) };
        logHost.Controls.Add(_log);

        Controls.Add(logHost);
        Controls.Add(progressHost);
        Controls.Add(header);
    }

    public void RefreshStatus()
    {
        _status.Text = _session.LastCheck is null
            ? "The structure has not been checked yet."
            : _session.LastCheck.Summary;
        _status.ForeColor = _session.LastCheck?.Status switch
        {
            ProvisionStatus.Ready => UiTheme.Ready,
            ProvisionStatus.Partial => UiTheme.Warn,
            ProvisionStatus.NotSetUp => UiTheme.Warn,
            _ => Color.Black
        };

        _dropPath.Text = ImportsFolder.DropText(_session.IsTestMode, _session.Host.SqlServer);
    }

    private void AppendLog(string line)
    {
        if (IsDisposed) return;
        if (InvokeRequired)
        {
            BeginInvoke(() => AppendLog(line));
            return;
        }
        if (_log.TextLength > 0) _log.AppendText(Environment.NewLine);
        _log.AppendText(line);
    }

    private async Task RunSetupAsync()
    {
        if (_busy) return;
        _busy = true;
        _setup.Enabled = false;
        _progress.Visible = true;
        _progress.Value = 0;
        try
        {
            AppendLog("Checking SharePoint structure…");
            var check = await _session.Provisioner.CheckAsync().ConfigureAwait(true);
            _session.LastCheck = check;
            RefreshStatus();
            AppendLog(check.Summary);
            if (check.Present.Count > 0) AppendLog("Present: " + string.Join(", ", check.Present));
            if (check.Missing.Count > 0) AppendLog("Missing: " + string.Join(", ", check.Missing));

            if (check.Status != ProvisionStatus.Ready)
                AppendLog("To create what is missing, use Settings › Data connection › Check / set up SharePoint (the one set-up for Electrotechnology Hub and Student Reporting).");
            _session.LastCheck = await _session.Provisioner.CheckAsync().ConfigureAwait(true);
            RefreshStatus();
        }
        catch (Exception ex)
        {
            AppendLog("Error: " + ex.Message);
            MessageBox.Show(this, ex.Message, "Set-up could not finish", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            _busy = false;
            _setup.Enabled = true;
            _progress.Visible = false;
        }
    }

    /// <summary>2.0.0: on SQL Server the drop folder is a local folder on this PC (no SharePoint).</summary>
    private string? DropDirectory => ImportsFolder.Directory(_session.IsTestMode, _session.Host.SqlServer);

    private void CheckDropFolder()
    {
        if (DropDirectory is not { } folder)
        {
            AppendLog("Use Import Agreements file or Import Unit Report file to choose a workbook from your computer.");
            AppendLog("The app reads the header row to tell the files apart, not the file name. " +
                      "Agreements files have an 'Agreements Monitoring' title and AGREEMENT_ID / STUDENT_ID headers " +
                      "(or the friendly names Agreement ID / Student ID). Unit Report files have 'BlkGrp Block Group Code' and 'Study Package Code' in the first row. " +
                      "Anything else is rejected with a message.");
            return;
        }

        Directory.CreateDirectory(folder);
        AppendLog("Drop folder: " + folder);
        var scan = ImportFileDetector.ScanFolder(folder);
        foreach (var line in scan.Log)
            AppendLog(line);
        if (scan.LatestAgreements is null && scan.LatestUnitReport is null && scan.Unknown.Count == 0)
            AppendLog("The folder is empty. You can drop an Agreements or Unit Report workbook here to try the header check.");
    }

    private async Task RunAgreementsImportAsync()
    {
        var path = AskForImportPath(ImportFileKind.Agreements, "Agreements files|*.xlsx;*.xlsm;*.csv|All files|*.*");
        if (path is null) return;
        try
        {
            var importer = new AgreementsImporter(_session.Store);
            AppendLog("Reading " + Path.GetFileName(path) + "…");
            var preview = importer.Preview(path);
            if (!preview.Succeeded)
            {
                AppendLog(preview.Message);
                MessageBox.Show(this, preview.Message, "Agreements import", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            foreach (var line in preview.Log) AppendLog(line);
            var confirm = MessageBox.Show(
                this,
                preview.SummaryFor(_session.Host.SqlServer) + Environment.NewLine + Environment.NewLine +
                "This will replace the Agreements roster so it matches this file (students who are not in the file will be removed). Continue?",
                "Confirm Agreements import",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);
            if (confirm != DialogResult.Yes)
            {
                AppendLog("Agreements import cancelled.");
                return;
            }

            _progress.Visible = true;
            using var hook = ImportProgressUi.Attach(this, _progress, _log, out var progress);
            var result = await importer.ApplyAsync(preview.KeptRows, preview, progress).ConfigureAwait(true);
            AppendLog(result.SummaryFor(_session.Host.SqlServer));
            if (result.Succeeded) await _session.AgreementsImportedAsync().ConfigureAwait(true);   // 4.0.0 (1 Dec 2026): clears the overdue Agreements alert, same as Import StudentOne Reports
            MessageBox.Show(this, result.SummaryFor(_session.Host.SqlServer), "Agreements import", MessageBoxButtons.OK,
                result.Succeeded ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            AppendLog("Error: " + ex.Message);
            MessageBox.Show(this, ex.Message, "Agreements import", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            _progress.Visible = false;
        }
    }

    private async Task RunUnitsImportAsync()
    {
        var path = AskForImportPath(ImportFileKind.UnitReport, "Unit Report files|*.xlsx;*.xlsm;*.csv|All files|*.*");
        if (path is null) return;
        try
        {
            var importer = new UnitReportImporter(_session.Store);
            AppendLog("Reading " + Path.GetFileName(path) + "…");
            var preview = importer.Preview(path);
            if (!preview.Succeeded)
            {
                AppendLog(preview.Message);
                MessageBox.Show(this, preview.Message, "Unit Report import", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            foreach (var line in preview.Log) AppendLog(line);
            var confirm = MessageBox.Show(
                this,
                preview.SummaryFor(_session.Host.SqlServer) + Environment.NewLine + Environment.NewLine +
                "This will match the unit staging list to this file. Only new, changed and removed rows are written. Unit flags and addresses are updated for students in the file. Students not in the file keep their existing flags. Continue?",
                "Confirm Unit Report import",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);
            if (confirm != DialogResult.Yes)
            {
                AppendLog("Unit Report import cancelled.");
                return;
            }

            _progress.Visible = true;
            using var hook = ImportProgressUi.Attach(this, _progress, _log, out var progress);
            var result = await importer.ApplyAsync(preview, progress).ConfigureAwait(true);
            AppendLog(result.SummaryFor(_session.Host.SqlServer));
            if (result.Succeeded) await _session.UnitReportImportedAsync().ConfigureAwait(true);   // 1.0.0: Tools, Health
            if (result.Succeeded && await _session.RecordProgressAsync(preview, path).ConfigureAwait(true) is { } progressLine) AppendLog(progressLine);   // 4.0.0 #53
            MessageBox.Show(this, result.SummaryFor(_session.Host.SqlServer), "Unit Report import", MessageBoxButtons.OK,
                result.Succeeded ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            AppendLog("Error: " + ex.Message);
            MessageBox.Show(this, ex.Message, "Unit Report import", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            _progress.Visible = false;
        }
    }

    private string? AskForImportPath(ImportFileKind kind, string filter)
    {
        var useFolder = MessageBox.Show(
            this,
            "Yes = use the newest recognised file of this type in the drop folder." + Environment.NewLine +
            "No = choose a file yourself." + Environment.NewLine +
            "Cancel = stop." + Environment.NewLine + Environment.NewLine +
            "File names are ignored. The app looks at the header row.",
            kind == ImportFileKind.Agreements ? "Import Agreements file" : "Import Unit Report file",
            MessageBoxButtons.YesNoCancel,
            MessageBoxIcon.Question);

        if (useFolder == DialogResult.Cancel) return null;
        if (useFolder == DialogResult.Yes)
        {
            if (DropDirectory is not { } folder)
            {
                MessageBox.Show(
                    this,
                    "Reading the SharePoint SAR_Imports library is not in this test build. Choose a file on this computer, or use Offline test mode and drop the file into the local test folder.",
                    "Drop folder",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return null;
            }

            Directory.CreateDirectory(folder);
            var scan = ImportFileDetector.ScanFolder(folder);
            var chosen = kind == ImportFileKind.Agreements ? scan.LatestAgreements : scan.LatestUnitReport;
            if (chosen is null)
            {
                MessageBox.Show(
                    this,
                    "No " + (kind == ImportFileKind.Agreements ? "Agreements" : "Unit Report") +
                    " file was recognised in the drop folder. Files are identified by their header row, not by file name.",
                    "Drop folder",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return null;
            }

            AppendLog("Using drop-folder file: " + chosen.FileName);
            return chosen.Path;
        }

        using var dialog = new OpenFileDialog
        {
            Filter = filter,
            Title = kind == ImportFileKind.Agreements ? "Select an Agreements file" : "Select a Unit Report file"
        };
        return dialog.ShowDialog(this) == DialogResult.OK ? dialog.FileName : null;
    }

}
