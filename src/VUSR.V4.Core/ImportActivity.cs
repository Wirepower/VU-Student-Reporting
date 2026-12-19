namespace VUSR.SharePoint.Core;

/// <summary>
/// Live import status for the Imports log and progress line, including SharePoint wait
/// messages that would otherwise only appear on the main window footer.
/// </summary>
public static class ImportActivity
{
    public static event Action<string>? Status;

    public static void Report(string message)
    {
        if (!string.IsNullOrWhiteSpace(message))
            Status?.Invoke(message);
    }
}
