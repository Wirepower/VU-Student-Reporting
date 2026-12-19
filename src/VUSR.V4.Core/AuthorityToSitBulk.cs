namespace VUSR.SharePoint.Core;

/// <summary>Who is included in a bulk Authority to Sit action, and why a ticked row is skipped.</summary>
public static class AuthorityToSitBulk
{
    public static string? SkipOutstanding(bool hasProfile, AtsPrecheckResult? result)
    {
        if (!hasProfile) return "The student was not found.";
        if (result is null) return "The pre-check has not finished.";
        if (result.Passed) return "The pre-check is Ready.";
        return null;
    }

    public static string? SkipPdf(bool hasProfile, bool approvedOrDone)
    {
        if (!hasProfile) return "The student was not found.";
        if (!approvedOrDone) return "The application is not approved.";
        return null;
    }
}

public sealed record AtsBulkItemResult(string AppointmentId, string Student, string Detail, bool Ok, bool Skipped);

public sealed class AtsBulkSummary
{
    public List<AtsBulkItemResult> Created { get; } = [];
    public List<AtsBulkItemResult> Skipped { get; } = [];
    public List<AtsBulkItemResult> Failed { get; } = [];
    public int Attempted => Created.Count + Failed.Count;
}
