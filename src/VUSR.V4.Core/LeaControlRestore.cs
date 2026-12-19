namespace VUSR.SharePoint.Core;

/// <summary>
/// Tracks Generate / Email Authority button enablement so a finished, failed or
/// timed-out run always restores the UI. The Student Units form maps this onto real controls.
/// </summary>
public sealed class LeaBusyState
{
    public bool Busy { get; set; }
    public bool WaitCursor { get; set; }
    public bool GenerateEnabled { get; set; } = true;
    public bool EmailAuthorityEnabled { get; set; } = true;
    public bool EmailProfilingEnabled { get; set; } = true;
    public int VisibilityRefreshCount { get; set; }

    public void Begin()
    {
        Busy = true;
        WaitCursor = true;
        GenerateEnabled = false;
        EmailAuthorityEnabled = false;
        EmailProfilingEnabled = false;
    }

    /// <summary>Always restore enablement and ask the form to re-run visibility rules.</summary>
    public void Restore()
    {
        Busy = false;
        WaitCursor = false;
        GenerateEnabled = true;
        EmailAuthorityEnabled = true;
        EmailProfilingEnabled = true;
        VisibilityRefreshCount++;
    }
}
