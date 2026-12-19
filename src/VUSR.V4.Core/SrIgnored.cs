namespace VUSR.SharePoint.Core;

/// <summary>EHA-115 (Saturday 12 Dec 2026): Student Reporting used to swallow some handled errors in empty catch blocks, so they left no trace.
/// They now come here. The Hub points <see cref="Sink"/> at its own log (logs\hub-yyyyMMdd.log: type and message only, secrets masked);
/// standalone, they go to the debug output. Never throws, never changes what the caller does next.</summary>
public static class SrIgnored
{
    public static Action<string, string, Exception>? Sink { get; set; }
    public static void Note(string area, string what, Exception ex)
    {
        try { if (Sink is { } s) s(area, what, ex); else System.Diagnostics.Debug.WriteLine($"{area}: {what}: {ex.GetType().Name}"); }
        catch { /* logging must never break the caller, so this one catch stays empty on purpose */ }
    }
}
