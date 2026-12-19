namespace VUSR.SharePoint.Core;

/// <summary>Recipients for Authority to Sit and Student units LEA emails. The Student units window and the Authority to Sit
/// applications page both call this, so To and Cc stay the same: the student's personal email, the employer, the template's fixed Cc,
/// the legacy admin Cc and Settings Admin Cc, deduplicated. There is no teacher Cc.</summary>
public static class LeaMail
{
    public static (string To, string Cc) Recipients(StudentProfile? profile, string? templateCc, string? adminCc = null)
    {
        var to = profile?.PersonalEmail ?? "";
        var cc = EmailAddressList.Merge(LeaGating.LegacyAdminCc, templateCc, profile?.EmployerEmail, adminCc);
        return (to, cc);
    }
}
