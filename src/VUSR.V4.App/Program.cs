using System.Text;
using System.Windows.Forms;

namespace VUSR.SharePoint.App;

internal static class Program
{
    [STAThread]
    private static void Main()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        ApplicationConfiguration.Initialize();
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);

        // 19 Dec 2026: ask about the VU VPN before the main window opens or SQL is touched. Exit (or the X) closes the app.
        if (!VpnStartupPromptForm.ConfirmBeforeStart()) return;

        Application.Run(new MainShellForm());
    }
}
