using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>
/// Agreements Monitoring and Unit Report imports. Hosted on the Settings Imports
/// tab (Settings password) and on the Admin upload screen (Owner/Admin password).
/// No other settings are shown here.
/// </summary>
internal sealed class MonthlyImportsPanel : UserControl
{
    private readonly AppSession _session;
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

    public MonthlyImportsPanel(AppSession session, string heading, bool hostedInSettings = false)
    {
        _session = session;
        Dock = DockStyle.Fill;
        BackColor = Color.White;

        var header = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            ColumnCount = 1,
            Padding = new Padding(16, 12, 16, 8)
        };
        header.Controls.Add(UiTheme.Heading(heading));
        header.Controls.Add(new Label
        {
            AutoSize = true,
            MaximumSize = new Size(700, 0),
            Padding = new Padding(0, 6, 0, 6),
            // 4.0.0 (Frank 23 Nov 3:26pm and 3:35pm): only the two imports. The drop folder check runs by itself and reports anything missing.
            Text = "Load the StudentOne reports here: Agreements Monitoring and the Unit Report. Import them as often as you can. " +
                   "Each import is logged with your name. Settings for Student Reporting are in Settings, Student reporting."
        });
        // EHA-57 (5 Dec 2026 build): the drop area, approved 4 Dec 2026.
        header.Controls.Add(new Label
        {
            AutoSize = true,
            MaximumSize = new Size(700, 0),
            Padding = new Padding(0, 0, 0, 6),
            Text = "Drag an Agreements or Unit Report workbook onto the box below, straight from an Outlook email or a folder. " +
                   "You can also use the buttons. The app checks the header row to work out which report it is."
        });
        header.Controls.Add(_dropPath);

        var buttons = new FlowLayoutPanel
        {
            AutoSize = true,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = true,
            Padding = new Padding(0, 4, 0, 8)
        };
        var checkDrop = UiTheme.SecondaryButton("Check drop folder");
        checkDrop.AutoSize = true;
        checkDrop.Width = 170;
        checkDrop.Click += (_, _) => CheckDropFolder();
        var importAgreements = UiTheme.SecondaryButton("Import Agreements file");
        importAgreements.AutoSize = true;
        importAgreements.Width = 200;
        importAgreements.Click += async (_, _) => await RunAgreementsImportAsync();
        var importUnits = UiTheme.SecondaryButton("Import Unit Report file");
        importUnits.AutoSize = true;
        importUnits.Width = 210;
        importUnits.Click += async (_, _) => await RunUnitsImportAsync();
        var importUpdates = UiTheme.SecondaryButton("Import Updates List");
        importUpdates.AutoSize = true;
        importUpdates.Width = 180;
        importUpdates.Click += async (_, _) => await RunUpdatesListImportAsync();
        checkDrop.Visible = false;   // 4.0.0: runs automatically before each import
        buttons.Controls.Add(importAgreements);
        buttons.Controls.Add(importUnits);
        buttons.Controls.Add(importUpdates);
        header.Controls.Add(buttons);

        var progressHost = new Panel { Dock = DockStyle.Top, Height = 22, Padding = new Padding(16, 0, 16, 4) };
        _progress.Dock = DockStyle.Fill;
        progressHost.Controls.Add(_progress);

        var logHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(16, 4, 16, 16) };
        logHost.Controls.Add(_log);
        var dropHost = new Panel { Dock = DockStyle.Top, Height = 132, Padding = new Padding(16, 0, 16, 8) };
        dropHost.Controls.Add(new ImportDropArea(ImportDroppedAsync, AppendLog) { Dock = DockStyle.Fill });

        Controls.Add(logHost);
        Controls.Add(progressHost);
        Controls.Add(dropHost);
        Controls.Add(header);
        RefreshStatus();
        _log.Text = ImportDrop.Ready;
    }

    /// <summary>4.0.0: starts one import straight away (from the overdue import alert).</summary>
    internal async void Start(bool agreements)
    {
        try { _ = agreements ? await RunAgreementsImportAsync() : await RunUnitsImportAsync(); }
        catch (Exception ex) { AppendLog("Error: " + LeaLog.Sanitize(ex.Message)); }
    }

    public void RefreshStatus() => _dropPath.Text = ImportsFolder.DropText(_session.IsTestMode, Sql);

    /// <summary>2.0.0: the Hub is on SQL Server, so the drop folder is local and nothing mentions SharePoint.</summary>
    private bool Sql => _session.Host.SqlServer;
    private string? DropDirectory => ImportsFolder.Directory(_session.IsTestMode, Sql);

    private void AppendLog(string line)
    {
        if (IsDisposed) return;
        if (InvokeRequired)
        {
            BeginInvoke(() => AppendLog(line));
            return;
        }
        if (_log.Text == ImportDrop.Ready) _log.Clear();
        if (_log.TextLength > 0) _log.AppendText(Environment.NewLine);
        _log.AppendText(line);
    }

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

    private async Task<bool> RunAgreementsImportAsync(string? dropped = null)
    {
        if (dropped is null) CheckDropFolder();
        var path = dropped ?? AskForImportPath(ImportFileKind.Agreements, "Agreements files|*.xlsx;*.xlsm;*.csv|All files|*.*");
        if (path is null) return false;
        try
        {
            var importer = new AgreementsImporter(_session.Store);
            AppendLog("Reading " + Path.GetFileName(path) + "…");
            var preview = importer.Preview(path);
            if (!preview.Succeeded)
            {
                AppendLog(preview.Message);
                MessageBox.Show(this, preview.Message, "Agreements import", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            foreach (var line in preview.Log) AppendLog(line);
            var confirm = MessageBox.Show(
                this,
                preview.SummaryFor(Sql) + Environment.NewLine + Environment.NewLine +
                "This will replace the Agreements roster so it matches this file (students who are not in the file will be removed). Continue?",
                "Confirm Agreements import",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);
            if (confirm != DialogResult.Yes)
            {
                AppendLog("Agreements import cancelled.");
                return false;
            }

            _progress.Visible = true;
            using var hook = ImportProgressUi.Attach(this, _progress, _log, out var progress);
            var result = await importer.ApplyAsync(preview.KeptRows, preview, progress).ConfigureAwait(true);
            AppendLog(result.SummaryFor(Sql));
            if (result.Succeeded) await _session.AgreementsImportedAsync().ConfigureAwait(true);   // 4.0.0 overdue import reminder
            await LogImportAsync("Agreements", Path.GetFileName(path), result.Succeeded, result.SummaryFor(Sql)).ConfigureAwait(true);
            MessageBox.Show(this, result.SummaryFor(Sql), "Agreements import", MessageBoxButtons.OK,
                result.Succeeded ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            return result.Succeeded;
        }
        catch (Exception ex)
        {
            AppendLog("Error: " + ex.Message);
            MessageBox.Show(this, ex.Message, "Agreements import", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return false;
        }
        finally
        {
            _progress.Visible = false;
        }
    }

    private async Task<bool> RunUnitsImportAsync(string? dropped = null)
    {
        if (dropped is null) CheckDropFolder();
        var path = dropped ?? AskForImportPath(ImportFileKind.UnitReport, "Unit Report files|*.xlsx;*.xlsm;*.csv|All files|*.*");
        if (path is null) return false;
        try
        {
            var importer = new UnitReportImporter(_session.Store);
            AppendLog("Reading " + Path.GetFileName(path) + "…");
            var preview = importer.Preview(path);
            if (!preview.Succeeded)
            {
                AppendLog(preview.Message);
                MessageBox.Show(this, preview.Message, "Unit Report import", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            foreach (var line in preview.Log) AppendLog(line);
            var confirm = MessageBox.Show(
                this,
                preview.SummaryFor(Sql) + Environment.NewLine + Environment.NewLine +
                "This will match the unit staging list to this file. Only new, changed and removed rows are written. Unit flags and addresses are updated for students in the file. Students not in the file keep their existing flags. Continue?",
                "Confirm Unit Report import",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);
            if (confirm != DialogResult.Yes)
            {
                AppendLog("Unit Report import cancelled.");
                return false;
            }

            _progress.Visible = true;
            using var hook = ImportProgressUi.Attach(this, _progress, _log, out var progress);
            var result = await importer.ApplyAsync(preview, progress).ConfigureAwait(true);
            await LogImportAsync("Unit Report", Path.GetFileName(path), result.Succeeded, result.SummaryFor(Sql)).ConfigureAwait(true);
            AppendLog(result.SummaryFor(Sql));
            if (result.Succeeded) await _session.UnitReportImportedAsync().ConfigureAwait(true);   // 1.0.0: Tools, Health
            if (result.Succeeded && await _session.RecordProgressAsync(preview, path).ConfigureAwait(true) is { } progressLine) AppendLog(progressLine);   // 4.0.0 #53
            MessageBox.Show(this, result.SummaryFor(Sql), "Unit Report import", MessageBoxButtons.OK,
                result.Succeeded ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            return result.Succeeded;
        }
        catch (Exception ex)
        {
            AppendLog("Error: " + ex.Message);
            MessageBox.Show(this, ex.Message, "Unit Report import", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return false;
        }
        finally
        {
            _progress.Visible = false;
        }
    }

    /// <summary>EHA-57: imports the dropped files. Each file gets a "Dropped" line, then "Header row matched" and the import result, or a
    /// "Skipped" line. A skipped file never stops the others. The usual confirm box still shows before each import.</summary>
    private bool _dropBusy;
    private async Task ImportDroppedAsync(IReadOnlyList<ImportDrop.Dropped> files)
    {
        if (_dropBusy) { AppendLog(ImportDrop.Stamp(DateTime.Now, "An import is already running. Drop the next file when it has finished.")); return; }
        _dropBusy = true;
        try
        {
            foreach (var f in files) AppendLog(ImportDrop.Stamp(DateTime.Now, ImportDrop.DroppedLine(f)));
            foreach (var step in ImportDrop.Plan(files))
            {
                if (step.Skip is not null) { AppendLog(ImportDrop.Stamp(DateTime.Now, ImportDrop.SkippedLine(step))); continue; }
                AppendLog(ImportDrop.Stamp(DateTime.Now, ImportDrop.MatchedLine(step.Kind) + " (" + Path.GetFileName(step.File.Path) + ")"));
                _ = step.Kind == ImportFileKind.Agreements ? await RunAgreementsImportAsync(step.File.Path).ConfigureAwait(true) : await RunUnitsImportAsync(step.File.Path).ConfigureAwait(true);
            }
        }
        finally { _dropBusy = false; }
    }

    /// <summary>4.0.0: every import is logged by name in the Hub audit (no student details, file name and outcome only).</summary>
    private async Task LogImportAsync(string kind, string file, bool ok, string summary)
    {
        if (_session.Host.ActivityAudit is not { } audit) return;
        var first = summary.Split('\n')[0].Trim();
        try { await audit($"Import StudentOne Reports: {kind} import {(ok ? "finished" : "did not finish")} ({file}). {LeaLog.Sanitize(first)}"); }
        catch (Exception ex) { AppendLog("The import worked but the audit line was not saved: " + LeaLog.Sanitize(ex.Message)); }
    }

    private string? AskForImportPath(ImportFileKind kind, string filter)
    {
        var owner = FindForm() as IWin32Window ?? this;
        var useFolder = MessageBox.Show(
            owner,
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
                    owner,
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
                    owner,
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
        return dialog.ShowDialog(owner) == DialogResult.OK ? dialog.FileName : null;
    }

    private async Task RunUpdatesListImportAsync()
    {
        using var dialog = new OpenFileDialog
        {
            Title = "Select Updates List (Updates.csv)",
            Filter = "Updates CSV|*.csv|All files|*.*",
            CheckFileExists = true
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;

        try
        {
            if (!UpdatesListImporter.TryRead(dialog.FileName, out var studentDate, out var unitsDate, out var version))
            {
                const string msg = "Could not read database update dates from that CSV file. Expected Updates.csv headers (StudentDatabaseDate / DatabaseUpdateDate).";
                AppendLog(msg);
                MessageBox.Show(this, msg, "Updates List import", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            var fields = new Dictionary<string, object?>();
            if (studentDate is { } sd) fields["StudentDatabaseDate"] = sd.ToString("yyyy-MM-dd");
            if (unitsDate is { } ud) fields["DatabaseUpdateDate"] = ud.ToString("yyyy-MM-dd");
            if (!string.IsNullOrWhiteSpace(version)) fields["VersionNumber"] = version;
            if (fields.Count == 0)
            {
                AppendLog("Updates.csv contained no date fields to apply.");
                return;
            }

            var existing = await _session.Store.GetItemsAsync(SharePointSchema.Updates).ConfigureAwait(true);
            if (existing.Count > 0 && existing[0].TryGetValue("id", out var id) && id is not null)
                await _session.Store.UpdateItemFieldsAsync(SharePointSchema.Updates, id, fields).ConfigureAwait(true);
            else
                await _session.Store.AddItemsAsync(SharePointSchema.Updates, [fields]).ConfigureAwait(true);

            var summary = $"Applied Updates List from {Path.GetFileName(dialog.FileName)} (Students: {studentDate?.ToString("dd/MM/yyyy") ?? "—"}, Units: {unitsDate?.ToString("dd/MM/yyyy") ?? "—"}).";
            AppendLog(summary);
            MessageBox.Show(this, summary, "Updates List import", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            var err = "Updates List import failed: " + LeaLog.Sanitize(ex.Message);
            AppendLog(err);
            MessageBox.Show(this, err, "Updates List import", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
}
