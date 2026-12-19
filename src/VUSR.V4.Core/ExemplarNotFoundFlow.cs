namespace VUSR.SharePoint.Core;

/// <summary>
/// V3.2 Teacher Home flow when a selected student's Exemplar lookup returns
/// "Student not found": prompt for a profiling email, save the override, and retry once.
/// Cancel or a blank entry leaves the status as not found and does not save.
/// </summary>
public static class ExemplarNotFoundFlow
{
    public const string PromptTitle = "Profiling email";
    public const string StudentNotFoundStatus = "Student not found";
    public const string RetryStatus = "Retrying with profiling email...";

    public static string PromptMessage(string? firstName, string? lastName)
    {
        var name = ((firstName ?? "") + " " + (lastName ?? "")).Trim();
        if (name.Length == 0) name = "this student";
        return "No matching Exemplar student was found for " + name + "." +
               Environment.NewLine + Environment.NewLine +
               "Enter the student's Exemplar profiling email address to try again (or leave blank to skip):";
    }

    public static bool ShouldPrompt(ExemplarProfileLookup? lookup) =>
        lookup is { IsConfigured: true, IsSuccessful: false } &&
        string.Equals(lookup.StatusText, StudentNotFoundStatus, StringComparison.OrdinalIgnoreCase);

    /// <summary>V3.2 InputBox: retry and save only when the entered value is not blank. Cancel returns blank.</summary>
    public static bool ShouldSaveAndRetry(string? enteredEmail) =>
        !string.IsNullOrWhiteSpace(enteredEmail);

    public static async Task<ExemplarProfileLookup> PromptSaveAndRetryAsync(
        ISiteStore store,
        string studentId,
        string firstName,
        string lastName,
        ExemplarProfileLookup firstLookup,
        string? currentLookupEmail,
        Func<string, string, string?, string?> prompt,
        Func<string, string, string, CancellationToken, Task<ExemplarProfileLookup>> retryLookup,
        CancellationToken cancellationToken = default)
    {
        if (!ShouldPrompt(firstLookup))
            return firstLookup;

        var entered = prompt(PromptMessage(firstName, lastName), PromptTitle, currentLookupEmail);
        if (!ShouldSaveAndRetry(entered))
            return firstLookup;

        var email = entered!.Trim();
        await ExemplarOverrides.SetAsync(store, studentId, email, cancellationToken).ConfigureAwait(false);
        return await retryLookup(firstName, lastName, email, cancellationToken).ConfigureAwait(false);
    }
}
