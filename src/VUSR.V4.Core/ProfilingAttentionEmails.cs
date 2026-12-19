namespace VUSR.SharePoint.Core;

/// <summary>One bulk Profiling Correspondence email, ready to open as a draft or send.</summary>
public sealed record AttentionEmail(string StudentId, string Name, MailDraft Draft);

/// <summary>4.0.0 Profiling attention (Frank, 6 Dec 2026 11:56am): Create emails for the ticked students. Each email is the existing Profiling
/// Correspondence (same template, same units intro and Units requiring improvement list, To the student, Cc the employer and the admin Cc,
/// the same signature), made with <see cref="ProfilingCorrespondenceCompose"/> exactly as the single Email Profiling button makes it.
/// The units come from the saved scan figures shown on the tab.</summary>
public static class ProfilingAttentionEmails
{
    public static async Task<IReadOnlyList<AttentionEmail>> BuildAsync(ISiteStore store, AppSettings? settings, IEnumerable<AttentionResult> ticked,
        string teacherName, DateTime today, Func<string, StudentProfile?>? profileOf = null, CancellationToken ct = default)
    {
        EmailSignatureChoice? signature = null;
        try { signature = await EmailSignature.LoadChoiceAsync(store, settings, AppVersion.Current, ct).ConfigureAwait(false); }
        catch (Exception ex) when (ex is not OperationCanceledException) { LeaLog.Write("Bulk profiling: signature not loaded (" + ex.GetType().Name + ")."); }
        string? adminCc = null;
        try { adminCc = (await EmailDirectory.LoadAddressesAsync(store, ct).ConfigureAwait(false)).AdminCc; }
        catch (Exception ex) when (ex is not OperationCanceledException) { /* routing CC is optional, as for the single button */ }

        var quals = new Dictionary<string, (QualificationDefinition Q, ProfilingEmailTemplate T, IReadOnlyList<ProfilingUnitSetting> U)>(StringComparer.OrdinalIgnoreCase);
        var list = new List<AttentionEmail>();
        foreach (var r in ticked)
        {
            ct.ThrowIfCancellationRequested();
            if (!r.Checked) continue;   // a Couldn't check row has no figures to send
            if (!quals.TryGetValue(r.Qualification, out var qe))
            {
                QualificationDefinition q;
                try { q = (await QualificationStore.ResolveAsync(store, r.Qualification, ct).ConfigureAwait(false)).Qualification; }
                catch (Exception ex) when (ex is not OperationCanceledException) { q = Qualifications.Uee30820; }
                var (t, u) = await ProfilingCorrespondenceCompose.LoadAsync(store, q, ct).ConfigureAwait(false);
                quals[r.Qualification] = qe = (q, t, u);
            }
            var profile = profileOf?.Invoke(StudentId.Normalize(r.StudentId)) ?? new StudentProfile
            {
                StudentId = r.StudentId, GivenName = r.GivenName, FamilyName = r.FamilyName, PersonalEmail = r.StudentEmail, EmployerEmail = r.EmployerEmail,
            };
            var (subject, html) = ProfilingCorrespondenceCompose.Compose(qe.T, qe.U, qe.Q, ProfilingAttention.Snapshot(r),
                profile.GivenName, profile.FamilyName, StudentId.Normalize(r.StudentId), teacherName, today);
            var applied = EmailSignature.Apply(html, signature);
            var (to, cc) = LeaMail.Recipients(profile, null, adminCc);
            list.Add(new AttentionEmail(r.StudentId, r.Name, new MailDraft
            {
                To = to, Cc = cc, Subject = subject, HtmlBody = applied.Html, PreserveOutlookDefaultSignature = applied.PreserveOutlookDefault,
            }));
        }
        return list;
    }
}

/// <summary>4.0.0 (Frank, 6 Dec 2026 12:11pm): teachers send Profiling Correspondence to several ticked students through the existing Teacher Home
/// email path (pick "Profiling Correspondence" as the email subject, tick the students, Submit). Each student's email is made with
/// <see cref="ProfilingCorrespondenceCompose"/> from that student's own live Exemplar figures, read with the same code as the single Email
/// Profiling button (AuthorityToSitPrecheck.LoadProfilingAsync), one student at a time.</summary>
public static class ProfilingCorrespondenceBulk
{
    public static bool IsProfilingSubject(string? subject) =>
        string.Equals(subject?.Trim(), ProfilingCorrespondence.TemplateTitle, StringComparison.OrdinalIgnoreCase);

    public sealed record Item(StudentProfile Student, MailDraft? Draft, string? Problem);

    /// <summary>Teacher Home's email subject list with "Profiling Correspondence" added once, in alphabetical order. The general template
    /// list (Settings, Email templates) still hides the Profiling Correspondence rows.</summary>
    public static IReadOnlyList<string> TeacherSubjects(IEnumerable<string> subjects)
    {
        var list = subjects.Where(s => !string.IsNullOrWhiteSpace(s)).ToList();
        if (!list.Any(IsProfilingSubject)) list.Add(ProfilingCorrespondence.TemplateTitle);
        list.Sort(StringComparer.OrdinalIgnoreCase);
        return list;
    }

    public static async Task<IReadOnlyList<Item>> ComposeAsync(ISiteStore store, AppSettings? settings, IReadOnlyList<StudentProfile> profiles, string teacherName,
        Func<StudentProfile, Task<(QualificationDefinition Q, ProfilingSnapshot? Snapshot, string Detail)>> lookup, DateTime today, CancellationToken ct = default)
    {
        EmailSignatureChoice? signature = null;
        try { signature = await EmailSignature.LoadChoiceAsync(store, settings, AppVersion.Current, ct).ConfigureAwait(false); }
        catch (Exception ex) when (ex is not OperationCanceledException) { LeaLog.Write("Profiling correspondence: signature not loaded (" + ex.GetType().Name + ")."); }
        string? adminCc = null;
        try { adminCc = (await EmailDirectory.LoadAddressesAsync(store, ct).ConfigureAwait(false)).AdminCc; }
        catch (Exception ex) when (ex is not OperationCanceledException) { /* routing CC is optional, as for the single button */ }
        var loaded = new Dictionary<string, (ProfilingEmailTemplate T, IReadOnlyList<ProfilingUnitSetting> U)>(StringComparer.OrdinalIgnoreCase);
        var items = new List<Item>();
        foreach (var p in profiles)
        {
            ct.ThrowIfCancellationRequested();
            (QualificationDefinition Q, ProfilingSnapshot? Snapshot, string Detail) found;
            try { found = await lookup(p).ConfigureAwait(false); }
            catch (Exception ex) when (ex is not OperationCanceledException) { items.Add(new Item(p, null, "Exemplar did not respond (" + ex.GetType().Name + ").")); continue; }
            if (found.Snapshot is not { Loaded: true })
            {
                items.Add(new Item(p, null, string.IsNullOrWhiteSpace(found.Detail) ? LeaGating.ApiUnavailableText : found.Detail));
                continue;
            }
            if (!loaded.TryGetValue(found.Q.Code, out var tu))
                loaded[found.Q.Code] = tu = await ProfilingCorrespondenceCompose.LoadAsync(store, found.Q, ct).ConfigureAwait(false);
            var (subject, html) = ProfilingCorrespondenceCompose.Compose(tu.T, tu.U, found.Q, found.Snapshot, p.GivenName, p.FamilyName, StudentId.Normalize(p.StudentId), teacherName, today);
            var applied = EmailSignature.Apply(html, signature);
            var (to, cc) = LeaMail.Recipients(p, null, adminCc);
            items.Add(new Item(p, new MailDraft { To = to, Cc = cc, Subject = subject, HtmlBody = applied.Html, PreserveOutlookDefaultSignature = applied.PreserveOutlookDefault }, null));
        }
        return items;
    }

    public static string ProblemsText(IEnumerable<Item> items) =>
        "The Profiling Correspondence email could not be made for:\n" +
        string.Join("\n", items.Where(i => i.Problem is not null).Select(i => $"{i.Student.StudentId} {i.Student.GivenName} {i.Student.FamilyName}: {i.Problem}"));
}
