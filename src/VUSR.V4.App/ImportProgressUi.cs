using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>Keeps the Imports log and progress bar moving, including SharePoint wait messages, so a long Retry-After never looks frozen.</summary>
internal static class ImportProgressUi
{
    public static IDisposable Attach(Control owner, ProgressBar bar, TextBox log, out IProgress<ProvisionProgress> progress)
    {
        void Write(string line)
        {
            if (owner.IsDisposed) return;
            if (owner.InvokeRequired)
            {
                owner.BeginInvoke(() => Write(line));
                return;
            }
            AppendOrReplace(log, line);
        }

        void OnStatus(string message) => Write(message);
        ImportActivity.Status += OnStatus;
        progress = new Progress<ProvisionProgress>(p =>
        {
            if (owner.IsDisposed) return;
            if (owner.InvokeRequired)
            {
                owner.BeginInvoke(() =>
                {
                    if (owner.IsDisposed) return;
                    bar.Maximum = Math.Max(p.Total, 1);
                    bar.Value = Math.Min(p.Current, bar.Maximum);
                    Write(p.Message);
                });
                return;
            }
            bar.Maximum = Math.Max(p.Total, 1);
            bar.Value = Math.Min(p.Current, bar.Maximum);
            Write(p.Message);
        });
        return new Unhook(() => ImportActivity.Status -= OnStatus);
    }

    internal static void AppendOrReplace(TextBox log, string line)
    {
        if (log.Lines is { Length: > 0 } lines && SameStatusLine(lines[^1], line))
        {
            var last = lines[^1];
            var start = log.TextLength - last.Length;
            if (start >= 0)
            {
                log.Select(start, last.Length);
                log.SelectedText = line;
                log.SelectionStart = log.TextLength;
                return;
            }
        }
        if (log.TextLength > 0) log.AppendText(Environment.NewLine);
        log.AppendText(line);
    }

    internal static bool SameStatusLine(string previous, string next)
    {
        return StatusKey(previous) is { } key && key == StatusKey(next);
    }

    static string? StatusKey(string line)
    {
        if (string.IsNullOrWhiteSpace(line)) return null;
        if (line.StartsWith("SharePoint asked us to wait", StringComparison.Ordinal))
            return "wait";
        var cut = line.IndexOf('\u2026');
        if (cut > 0) return line[..cut];
        return null;
    }

    sealed class Unhook(Action dispose) : IDisposable
    {
        public void Dispose() => dispose();
    }
}
