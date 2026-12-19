using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>7.0.0 (inside Electrotechnology Hub): what Electrotechnology Hub gives Student Reporting. One connection, one sign-in, one set of shared settings.</summary>
public sealed class StudentReportingHostOptions
{
    /// <summary>The Student Reporting site store on the Timetable's SharePoint site (teachers and qualifications already come from the Timetable),
    /// or the SAMPLE store (fictional data, NOT LIVE).</summary>
    public required ISiteStore Store { get; init; }
    public required IAuthService Auth { get; init; }
    /// <summary>True for the SAMPLE: local fictional data, never shown as live SharePoint.</summary>
    public required bool IsSample { get; init; }
    /// <summary>The Timetable connection (site URL, tenant and app IDs). Never saved over the Student Reporting settings file.</summary>
    public required string SiteUrl { get; init; }
    public string TenantId { get; init; } = "";
    public string ClientId { get; init; } = "";
    /// <summary>This person's email delivery from Settings › Email › Email delivery (per person): Generate or SendAutomatically.</summary>
    public required Func<string> EmailDelivery { get; init; }
    /// <summary>4.0.0 #24: the teacher's resit outcome line (student ID, unit, resit date), or null to keep the reminder wording.</summary>
    public Func<string, string, DateTime, string?>? ResitOutcomeLine { get; init; }
    /// <summary>6.0.0 EHA-125 (attendance sync): this year's absent and late counts for a student ID straight from the attendance register
    /// marks, or null when no register lists the student. Shown beside the notice counts, which are kept as they are.</summary>
    public Func<string, Task<RegisterAttendance?>>? RegisterAttendance { get; init; }
    /// <summary>Owner, Manager or an Admin with Student Reporting Full access (User Management roles, not SAR_Owners).</summary>
    public required Func<bool> CanUseOwnerScreens { get; init; }
    /// <summary>The signed-in teacher's own block groups (from the Timetable) shown first.</summary>
    public required Func<IReadOnlyList<string>> OwnGroups { get; init; }
    /// <summary>7.0.0: Owner, Manager or Admin (they can clear any passed resit reminder; teachers only for their own block groups).</summary>
    public Func<bool> IsStaff { get; init; } = () => false;
    /// <summary>1.0.0: may this person clear a passed resit reminder for (block group, unit)? Staff any. A teacher: own block groups, or a unit they taught that group this year.</summary>
    public Func<string, string, bool>? CanClearResit { get; init; }
    /// <summary>1.0.0 (Tools, Health): called after a Unit Report import succeeds, so the app can note when it was done for everyone.</summary>
    public Func<Task>? UnitReportImported { get; init; }
    /// <summary>4.0.0 #53: records progress history after a Unit Report import (the report's kept rows and the file name). Null result when
    /// progress history is off. Never fails the import.</summary>
    public Func<IReadOnlyList<IReadOnlyDictionary<string, object?>>, string, Task<string?>>? RecordProgress { get; init; }
    /// <summary>Called after Refresh Profiling in the Student units window so Authority to Sit applications can re-run its pre-check.</summary>
    public Func<Task>? ProfilingReloaded { get; init; }
    /// <summary>1.1.0: the student's unit tick overrides from Authority to Sit applications. Null (no overrides) while the Authority to Sit
    /// tick in Settings, Microsoft Bookings is off, so the Student units window works exactly as in 1.0.0.</summary>
    public Func<string, Task<IReadOnlyList<UnitTickOverride>>>? UnitTickOverrides { get; init; }
    /// <summary>1.1.0: clears an override the Unit Report has caught up with (audited by the app).</summary>
    public Func<UnitTickOverride, Task>? ClearUnitTickOverride { get; init; }
    /// <summary>True when the qualification code is a Electrotechnology Hub package (Settings › Packages). Its title and units come from the package.</summary>
    public Func<string, bool> IsPackageBacked { get; init; } = _ => false;
    /// <summary>2.0.0: the Hub is on SQL Server. Student Reporting reads SQL Server, so its status never asks for a SharePoint site URL.</summary>
    public bool SqlServer { get; init; }
    /// <summary>4.0.0 (SR audit decision 2): the Hub stores its data in SharePoint, so the SharePoint folder for Authority to Sit letters applies.</summary>
    public bool SharePointStorage { get; init; }
    /// <summary>A short status for the banner, for example "SAMPLE DATA – NOT LIVE".</summary>
    public string ModeLabel { get; init; } = "";
    /// <summary>Settings file folder. Default: the standalone's %AppData%\VUSR-SharePoint, so Exemplar, password and LEA folder settings carry over.</summary>
    public string? SettingsFile { get; init; }
    /// <summary>3.0.0 J: who may generate, email and sign Authority to Sit letters (authorised signers plus the Owner and Managers).
    /// Read each time a window opens. Default: nobody (a host that doesn't set it shows no letter controls).</summary>
    public Func<AtsAuthority> AtsAuthority { get; init; } = () => VUSR.SharePoint.Core.AtsAuthority.None;
    /// <summary>3.0.0 AQ: the ATS records for a student ID (with the shared copy's folder). Only called for authorised users.</summary>
    public Func<string, CancellationToken, Task<IReadOnlyList<AtsLetterRecord>>>? AtsLetters { get; init; }
    /// <summary>3.0.0 J and AQ: a letter was made or signed off. The Hub audits it and saves the ATS record (generator and signer).</summary>
    public Func<AtsLetterMade, Task>? AtsLetterMade { get; init; }
    /// <summary>3.0.0 L: writes one audit line in the Hub (Authority email defaults set, template repair). Null outside the Hub.</summary>
    public Func<string, Task>? Audit { get; init; }
    /// <summary>4.0.0 (Frank 23 Nov 3:35pm): shows Import StudentOne Reports (the "Can import StudentOne reports" tick, Owner and Managers always).</summary>
    public Func<bool> CanImportReports { get; init; } = () => false;
    /// <summary>14 Dec 2026 (Frank): shows Check Students Units (the "Can edit student units" tick in Edit user, Owner and Managers always). Read live. A host that
    /// does not set it (the standalone) keeps the button for everyone, as before.</summary>
    public Func<bool> CanEditStudentUnits { get; init; } = () => true;
    /// <summary>4.0.0: an Agreements import finished (the Hub records the date for the overdue import reminder).</summary>
    public Func<Task>? AgreementsImported { get; init; }
    /// <summary>4.0.0: one audit line for an import or a unit tick change, allowed for the people who may do it. Null outside the Hub.</summary>
    public Func<string, Task>? ActivityAudit { get; init; }
    /// <summary>4.0.0 #27 #28 #45: the students group settings and who may use the Apptrain email.</summary>
    public Func<StudentsHost> Students { get; init; } = () => new();
    /// <summary>4.0.0 #28 #45: the shared completion email log (single and bulk).</summary>
    public Func<Task<IReadOnlyList<CompletionSent>>>? CompletionLog { get; init; }
    /// <summary>Writes the log records for the emails that worked. False when it could not be saved.</summary>
    public Func<IReadOnlyList<CompletionSent>, Task<bool>>? CompletionLogged { get; init; }
}

/// <summary>Holds the implementations behind the shared interfaces. 7.0.0: built by Electrotechnology Hub (StudentReportingHost). The standalone's
/// own sign-in, connection settings, offline test mode switch and SharePoint setup are not here: they are the Timetable's.</summary>
/// <summary>6.0.0 EHA-125: a student's counts from the attendance register marks (this year), with the line for the tooltip.</summary>
public sealed record RegisterAttendance(int Absent, int Late, string Detail);

public sealed class AppSession
{
    public AppSettings Settings { get; private set; }
    public IAppSettingsStore SettingsStore { get; }
    public ISecretStore Secrets { get; }
    public IAuthService Auth { get; }
    public ISiteStore Store { get; }
    public ISharePointProvisioner Provisioner { get; }
    public IOwnerAccess OwnerAccess { get; }
    public LocalInstallSettingsStore InstallStore { get; }
    public LocalInstallSettings Install { get; private set; }
    /// <summary>True for the SAMPLE (fictional, NOT LIVE). Student Reporting's "test mode" paths are used for it.</summary>
    public bool IsTestMode { get; }
    public bool OwnerModeActive { get; set; }
    public ProvisionCheckResult? LastCheck { get; set; }
    public StudentReportingHostOptions Host { get; }
    /// <summary>14 Dec 2026: the signed-in person's role or ticks changed while Student Reporting is open (the Hub raises it), so the page asks the host again.</summary>
    public event Action? AccessChanged;
    public void RaiseAccessChanged() => AccessChanged?.Invoke();

    internal AppSession(StudentReportingHostOptions host, IAppSettingsStore settingsStore, ISecretStore secrets, LocalInstallSettingsStore? installStore = null)
    {
        Host = host;
        SettingsStore = settingsStore;
        Secrets = secrets;
        Settings = WithConnection(settingsStore.Load());
        InstallStore = installStore ?? new LocalInstallSettingsStore();
        Install = LoadInstall();
        IsTestMode = host.IsSample;
        Auth = host.Auth;
        Store = host.Store is CachingSiteStore ? host.Store : new CachingSiteStore(host.Store);
        Provisioner = new SharePointProvisioner(Store, SharePointSchema.ProvidedByVuTimetable, seedBuiltInTestStudent: host.IsSample);
        OwnerAccess = new TimetableOwnerAccess(host.CanUseOwnerScreens);
    }

    /// <summary>3.0.0 AQ: the earlier letters for a student (authorised users only: an unauthorised user makes no lookup). The ATS record and
    /// shared copy first, then AppData, then the LEA folder (P: drive) with the existing timeout.</summary>
    public Task<EarlierLetterResult> FindEarlierLettersAsync(string studentId, CancellationToken ct = default, ILeaFiles? files = null)
    {
        var authority = Host.AtsAuthority();
        if (!authority.Authorised) return Task.FromResult(EarlierLetterResult.Empty);
        var wanted = LeaOutputPaths.ConfiguredOrDefault(Settings.LeaOutputPath);
        var lea = Settings.OfflineTestMode && LeaOutputPaths.IsDefaultNetworkPath(wanted) ? null : wanted;
        return EarlierLetters.FindAsync(authority, studentId, Host.AtsLetters, lea, LeaOutputPaths.LocalDirectory, files, null, ct);
    }

    /// <summary>Starts Student Reporting inside Electrotechnology Hub.</summary>
    public static AppSession Start(StudentReportingHostOptions host)
    {
        // 3.0.0 item 14: Demo mode never reads or saves real secrets or this PC's Student Reporting settings
        var demo = TrainingHooks.DemoActive;
        ISecretStore secrets = demo ? new DemoSecretStore() : new DpapiSecretStore();
        if (!demo) ExemplarTokenCache.UseDisk(new DpapiTokenCache());
        var file = demo ? Path.Combine(Path.GetTempPath(), "VuTimetable-DEMO", "student-reporting-settings.json") : host.SettingsFile ?? AppPaths.SettingsFile;
        var store = new KeepConnectionSettingsStore(new JsonAppSettingsStore(file, secrets));
        var session = new AppSession(host, store, secrets);
        if (host.IsSample)
        {
            try { Task.Run(() => FrankTestStudent.EnsureInStoreAsync(session.Store)).GetAwaiter().GetResult(); }
            catch { /* the SAMPLE must still open if the local store is not set up yet */ }
        }
        return session;
    }

    /// <summary>For tests: no disk, no DPAPI.</summary>
    public static AppSession ForTests(StudentReportingHostOptions host, IAppSettingsStore settings, ISecretStore secrets, LocalInstallSettingsStore install) =>
        new(host, settings, secrets, install);

    AppSettings WithConnection(AppSettings s)
    {
        s.SharePointSiteUrl = Host.SiteUrl;
        s.TenantId = Host.TenantId;
        s.ClientId = Host.ClientId;
        s.OfflineTestMode = Host.IsSample;
        return s;
    }

    LocalInstallSettings LoadInstall()
    {
        var install = InstallStore.Load();
        // 7.0.0: email delivery is the Timetable's per-person setting (Generate draft unless the Owner or a Manager set Auto-send ON).
        install.EmailDelivery = EmailDeliveryOptions.Normalize(Host.EmailDelivery());
        return install;
    }

    public void SaveSettings() => SettingsStore.Save(Settings);

    public void ReloadInstallSettings() => Install = LoadInstall();

    /// <summary>Saves the per-PC options that are Student Reporting's own (Confirm before bulk send). Delivery is not saved here.</summary>
    public void SaveInstallSettings()
    {
        var onDisk = InstallStore.Load();
        onDisk.ConfirmBulkSend = Install.ConfirmBulkSend;
        InstallStore.Save(onDisk);
        Install = LoadInstall();
    }

    public void ReloadSettings() => Settings = WithConnection(SettingsStore.Load());

    /// <summary>1.0.0 (Tools, Health): whether this PC can look up Exemplar (a saved token, or a login with Java and the login jar).
    /// Reads the settings only. Nothing is shown, no login is tried and no secret leaves this method.</summary>
    public static bool ExemplarConfiguredOnThisPc(string? settingsFile = null)
    {
        try
        {
            var s = new JsonAppSettingsStore(settingsFile ?? AppPaths.SettingsFile, new DpapiSecretStore()).Load();
            return !string.IsNullOrWhiteSpace(s.ExemplarApiToken)
                || ExemplarLoginJar.CanAttemptLogin(s.ExemplarApiBaseUrl, savedUsername: s.ExemplarApiUsername, savedPassword: s.ExemplarApiPassword);
        }
        catch { return false; }
    }

    /// <summary>1.0.0 (Tools, Health): notes the Unit Report import on this PC and tells the app (shared). Never fails the import.</summary>
    public async Task AgreementsImportedAsync()
    {
        try { if (Host.AgreementsImported is { } f) await f(); } catch { /* reminder note only */ }
    }

    public async Task UnitReportImportedAsync()
    {
        HealthLog.Record(HealthLog.UnitReport, true, "Unit Report imported.");
        try { if (Host.UnitReportImported is { } f) await f(); } catch { /* health note only */ }
    }

    /// <summary>4.0.0 #53: the progress history line for the import log, or null when progress history is off.</summary>
    public async Task<string?> RecordProgressAsync(ImportResult preview, string path)
    {
        try { return Host.RecordProgress is { } f ? await f(preview.KeptRows, path) : null; }
        catch (Exception ex) { return "Progress history not recorded. Import the Unit Report again to record it. " + ex.Message; }
    }

    public async Task ProfilingReloadedAsync()
    {
        try { if (Host.ProfilingReloaded is { } f) await f(); } catch { /* the applications page refresh is optional */ }
    }

    /// <summary>1.1.0: the student's unit tick overrides, or none while Authority to Sit is off.</summary>
    public async Task<IReadOnlyList<UnitTickOverride>> UnitTickOverridesAsync(string studentId) =>
        Host.UnitTickOverrides is { } f ? await f(StudentId.Normalize(studentId)) : Array.Empty<UnitTickOverride>();

    public Task ClearUnitTickOverrideAsync(UnitTickOverride o) => Host.ClearUnitTickOverride is { } f ? f(o) : Task.CompletedTask;

    public string ConnectionStatusLine()
    {
        if (IsTestMode)
            return Host.ModeLabel.StartsWith("SAMPLE (REAL DATA", StringComparison.Ordinal) ? Host.ModeLabel + ". Real students from private files, local only, not SharePoint." : "SAMPLE DATA – NOT LIVE. Fictional local data, not SharePoint.";
        var site = string.IsNullOrWhiteSpace(Settings.SharePointSiteUrl) ? "no site URL set" : Settings.SharePointSiteUrl.Trim();
        var structure = LastCheck is null
            ? "structure not checked yet"
            : LastCheck.Status switch
            {
                ProvisionStatus.Ready => "SharePoint ready",
                ProvisionStatus.NotSetUp => "SharePoint not set up yet (Settings › Data connection)",
                ProvisionStatus.Partial => $"SharePoint partial ({LastCheck.Missing.Count} missing, Settings › Data connection)",
                _ => LastCheck.Status.ToString()
            };
        return $"{Auth.StatusLine} Site: {site}. {structure}.";
    }

    /// <summary>Saves Student Reporting's own settings but keeps the connection values already in the file, so the standalone app on the
    /// same PC keeps its own connection. The Timetable's connection is never written here.</summary>
    sealed class KeepConnectionSettingsStore(IAppSettingsStore inner) : IAppSettingsStore
    {
        public AppSettings Load() => inner.Load();
        public void Save(AppSettings settings)
        {
            var file = inner.Load();
            var (url, tenant, client, offline) = (settings.SharePointSiteUrl, settings.TenantId, settings.ClientId, settings.OfflineTestMode);
            settings.SharePointSiteUrl = file.SharePointSiteUrl; settings.TenantId = file.TenantId; settings.ClientId = file.ClientId; settings.OfflineTestMode = file.OfflineTestMode;
            try { inner.Save(settings); }
            finally { settings.SharePointSiteUrl = url; settings.TenantId = tenant; settings.ClientId = client; settings.OfflineTestMode = offline; }
        }
    }

    /// <summary>7.0.0: the owner screens follow the Timetable roles (User Management), not SAR_Owners.</summary>
    sealed class TimetableOwnerAccess(Func<bool> allowed) : IOwnerAccess
    {
        public Task<OwnerAccessResult> CheckAsync(string? userPrincipalName, CancellationToken cancellationToken = default) =>
            Task.FromResult(allowed()
                ? new OwnerAccessResult { Allowed = true }
                : new OwnerAccessResult { Allowed = false, Reason = "The Student Reporting owner screens are for the Owner, Managers and Admins with Student Reporting access (Users and tools › User Management)." });
    }
}
