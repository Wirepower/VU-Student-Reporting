using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>4.0.0 #27 (Frank 24 Nov 8:56pm, 8:59pm): the Employer and training contract panel under the student line on Teacher Home and
/// Student Units. The two employment ticks sit in it (behaviour and emails unchanged). Not shown for the test student.</summary>
internal sealed class EmployerContractPanel : Panel
{
    /// <summary>Round 3: was 132, which put the amber note (22 px at y 98) on top of the tick row (y 106) and cut it off below the 110 px panel in Student Units.</summary>
    public const int PanelHeight = 148;
    readonly Label _title = new() { Text = EmployerContract.Title, AutoSize = true, Font = new Font("Segoe UI Semibold", 10f), ForeColor = UiTheme.Accent, Location = new Point(10, 8) };
    readonly Label _chip = new() { AutoSize = true, Font = new Font("Segoe UI", 8.25f, FontStyle.Bold), BackColor = Color.FromArgb(255, 236, 179), ForeColor = Color.FromArgb(120, 70, 0), Padding = new Padding(6, 1, 6, 1), Location = new Point(200, 9) };
    readonly Label[] _labels = new Label[8], _values = new Label[8];
    readonly Label _note = new() { AutoSize = false, Font = new Font("Segoe UI", 8.25f), BackColor = Color.FromArgb(255, 243, 205), ForeColor = Color.FromArgb(110, 70, 0), Padding = new Padding(6, 3, 6, 3), Visible = false };
    public readonly Button EmailEmployer = new() { Text = "Email this employer", AutoSize = false, Size = new Size(140, 24), Font = new Font("Segoe UI", 8.25f), Name = "SrEmailEmployer" };
    /// <summary>The moved employment ticks and the unemployed since line.</summary>
    public readonly FlowLayoutPanel Ticks = new() { AutoSize = false, WrapContents = false, FlowDirection = FlowDirection.LeftToRight, Height = 22, BackColor = Color.Transparent };
    /// <summary>The amber note sits under the last row of details (rows end at y 96) and above the tick row (PanelHeight - 26).</summary>
    public const int NoteTop = 98, NoteHeight = 22, TickRowHeight = 22, TickBottomGap = 4;
    public StudentProfile? Profile { get; private set; }

    readonly int _designWidth;

    public EmployerContractPanel(int width)
    {
        _designWidth = width;
        Name = "SrEmployerPanel";
        Size = new Size(width, PanelHeight);
        BackColor = Color.White; BorderStyle = BorderStyle.FixedSingle; Visible = false;
        Controls.Add(_title); Controls.Add(_chip);
        EmailEmployer.Location = new Point(width - EmailEmployer.Width - 10, 6);
        Controls.Add(EmailEmployer);
        for (var i = 0; i < 8; i++)
        {
            var col = i < 4 ? 0 : 1; var row = i % 4;
            var x = col == 0 ? 10 : width / 2 + 10;
            _labels[i] = new Label { AutoSize = false, Size = new Size(140, 16), Location = new Point(x, 32 + row * 16), ForeColor = Color.FromArgb(85, 85, 85), Font = new Font("Segoe UI", 8.25f) };
            _values[i] = new Label { AutoSize = false, AutoEllipsis = true, Size = new Size(width / 2 - 160, 16), Location = new Point(x + 145, 32 + row * 16), Font = new Font("Segoe UI Semibold", 8.25f) };
            Controls.Add(_labels[i]); Controls.Add(_values[i]);
        }
        _note.Location = new Point(10, NoteTop); _note.Size = new Size(width - 20 - 0, 0);
        Controls.Add(_note);
        Ticks.Location = new Point(10, PanelHeight - TickRowHeight - TickBottomGap); Ticks.Width = width - 20;
        Controls.Add(Ticks);
    }

    /// <summary>14 Dec 2026 (Frank approved fit-right): the left side of Teacher Home stretches, so the panel gets wider than its design width. The second
    /// column of details starts at the middle again, the values take the room, Email this employer keeps its right margin, and the amber note and the tick
    /// row take the width. Every place is worked out from the design numbers and the page's scale <paramref name="k"/> (not from the current places), so
    /// the same width at the same scale always gives the same layout, whatever the earlier one was.</summary>
    internal void FitWidth(int widthPx, double k)
    {
        int S(double v) => (int)Math.Round(v * k, MidpointRounding.AwayFromZero);
        var wd = widthPx / k;   // the width in 100% design pixels
        EmailEmployer.Left = S(wd - EmailEmployer.Width / k - 10);
        for (var i = 0; i < 8; i++)
        {
            var x = i < 4 ? 10.0 : wd / 2 + 10;
            _labels[i].Left = S(x);
            _values[i].SetBounds(S(x + 145), _values[i].Top, S(x + 145 + (wd / 2 - 160)) - S(x + 145), _values[i].Height);
        }
        _note.Width = S(wd - 20);
        Ticks.Width = S(wd - 20);
    }

    /// <summary>Shows the panel for a student (hidden for the test student or no profile).</summary>
    public void Show(StudentProfile? p, DateTime today, int windowDays, int? outstandingCards, bool profilingException = false)
    {
        // 4.0.0 (approved 7:45pm): no outstanding profiling cards wording for a student whose profiling exception is in force.
        outstandingCards = ProfilingExceptions.CardsForTeacher(outstandingCards, profilingException);
        Profile = p;
        if (!EmployerContract.Shows(p)) { Visible = false; return; }
        var lines = EmployerContract.Lines(p!);
        for (var i = 0; i < 8; i++) { _labels[i].Text = lines[i].Label; _values[i].Text = lines[i].Value; }
        _chip.Text = EmployerContract.Chip(p!, today); _chip.Visible = _chip.Text != "";
        // 4.0.0 review 6 Dec (DPI): this runs after the page was scaled (or zoomed in Student Units), so the gap and the note height take
        // the panel's applied scale. At 100% they are 8 and 22 as before.
        var k = SrDpi.ScaleOf(this);
        _chip.Left = _title.Right + SrDpiLayout.Scaled(8, k);
        var note = EmployerContract.EndingSoonNote(p!, today, windowDays, outstandingCards);
        _note.Text = note ?? ""; _note.Visible = note is not null; _note.Height = note is null ? 0 : SrDpiLayout.Scaled(NoteHeight, k);
        EmailEmployer.Enabled = !string.IsNullOrWhiteSpace(p!.EmployerEmail);
        Visible = true;
    }

    /// <summary>Moves a control (an employment tick) into the panel. Its handlers stay attached, so behaviour is unchanged.</summary>
    public void Adopt(Control c)
    {
        c.Parent?.Controls.Remove(c);
        c.Margin = new Padding(0, 2, 16, 0);
        Ticks.Controls.Add(c);
    }
}
