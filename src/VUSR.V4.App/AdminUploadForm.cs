using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>
/// Opened by the Owner / Admin password. Only the monthly Agreements and Unit Report
/// imports are available — no settings can be edited here.
/// </summary>
internal sealed class AdminUploadForm : Form
{
    public AdminUploadForm(AppSession session)
    {
        UiTheme.ApplyFormDefaults(this);
        Text = "Admin — monthly imports";
        AutoScaleMode = AutoScaleMode.None;
        MinimumSize = new Size(640, 480);
        ClientSize = new Size(760, 560);
        StartPosition = FormStartPosition.CenterParent;
        BackColor = Color.White;
        var panel = new MonthlyImportsPanel(session, "Monthly imports");
        Controls.Add(panel);
        Shown += (_, _) => UiTheme.FitToWorkingArea(this);
    }
}
