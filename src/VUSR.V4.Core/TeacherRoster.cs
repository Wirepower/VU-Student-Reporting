using System.Globalization;

namespace VUSR.SharePoint.Core;

public sealed class StudentListItem
{
    public required string StudentId { get; init; }
    public string GivenName { get; init; } = "";
    public string FamilyName { get; init; } = "";
    public string Email { get; init; } = "";
    public string BlockGroupCode { get; init; } = "";

    /// <summary>Matches v3.2 Main student combo: "StudentID - Given Family - email".</summary>
    public string DisplayText =>
        string.IsNullOrWhiteSpace(Email)
            ? $"{StudentId} - {GivenName} {FamilyName}".Trim()
            : $"{StudentId} - {GivenName} {FamilyName} - {Email}";
}

public sealed class StudentProfile
{
    public string StudentId { get; init; } = "";
    public string GivenName { get; init; } = "";
    public string FamilyName { get; init; } = "";
    public string PersonalEmail { get; init; } = "";
    public string Mobile { get; init; } = "";
    public string Address { get; init; } = "";
    public string EmployerGivenName { get; init; } = "";
    public string EmployerSurname { get; init; } = "";
    public string EmployerName { get; init; } = "";
    public string EmployerEmail { get; init; } = "";
    public string BlockGroupCode { get; init; } = "";
    public string ApprenticeshipClientId { get; init; } = "";
    public string Course { get; init; } = "";
    public string CourseTitle { get; init; } = "";
    public string CourseLocation { get; init; } = "";
    public int Absent { get; init; }
    public int LateArrival { get; init; }
    public int EarlyDeparture { get; init; }
    public int YearlyAbsent { get; init; }
    public int YearlyLateArrival { get; init; }
    public int YearlyEarlyDeparture { get; init; }
    public IReadOnlyDictionary<string, bool> UnitFlags { get; init; } = new Dictionary<string, bool>();
    public string ResitLabel { get; init; } = "";
    /// <summary>7.0.0: every booked resit for the student (upcoming and passed, cleared passed ones left out).</summary>
    public IReadOnlyList<ResitReminder> Resits { get; init; } = [];
    public string? EmploymentStatus { get; init; }
    public DateTime? DateOfUnemployment { get; init; }
    public DateTime? LastStudentReportDate { get; init; }
    // 4.0.0 #27 (Frank 24 Nov 8:56pm): employer and training contract, from SAR_AgreementsDetails. Epsilon dates are the training contract dates.
    public string EmployerContactPhone { get; init; } = "";
    public string EmployerAbn { get; init; } = "";
    public string AgreementStatus { get; init; } = "";
    public DateTime? EpsilonStartDate { get; init; }
    public DateTime? EpsilonEndDate { get; init; }
    public DateTime? ActualEndDate { get; init; }
    public string NumberUnitsCompleted { get; init; } = "";
    public string CourseHoursCompleted { get; init; } = "";
    /// <summary>Date this student first left the Agreements sheet while near completion. Empty while they are on the sheet. Not shown.</summary>
    public DateTime? AgreementsDropOffDate { get; init; }
}

/// <summary>4.0.0 #32: one agreement row (duplicates of a student ID are their own rows).</summary>
public sealed record AgreementRow(string StudentId, string GivenName, string FamilyName, string BlockGroupCode, string Course, string EmployerName,
    string AgreementStatus, DateTime? EpsilonStartDate, DateTime? EpsilonEndDate, DateTime? ActualEndDate);

public sealed class TeacherRoster
{
    private readonly ISiteStore _store;
    private IReadOnlyList<IReadOnlyDictionary<string, object?>>? _agreements;
    private IReadOnlyList<IReadOnlyDictionary<string, object?>>? _logs;
    private IReadOnlyList<IReadOnlyDictionary<string, object?>>? _resits;
    private IReadOnlyList<IReadOnlyDictionary<string, object?>>? _employment;
    private IReadOnlyList<IReadOnlyDictionary<string, object?>>? _updates;
    private IReadOnlyList<IReadOnlyDictionary<string, object?>>? _extraFlags;
    private string? _loadedStamp;

    public TeacherRoster(ISiteStore store) => _store = store;

    /// <summary>Today's date for the resit reminders (passed or upcoming). Tests set it.</summary>
    public Func<DateTime> Today { get; init; } = () => DateTime.Today;

    public DateTime? StudentDatabaseDate { get; private set; }
    public DateTime? UnitsDatabaseDate { get; private set; }
    /// <summary>Set when a required list could not be read. Empty lists from a missing list or a failed call are not treated as success.</summary>
    public string? LastLoadError { get; private set; }

    static readonly string[] ReloadLists =
    [
        SharePointSchema.AgreementsDetails, SharePointSchema.StudentLogs, SharePointSchema.ElectricalResit,
        SharePointSchema.StudentEmploymentStatus, SharePointSchema.Updates, SharePointSchema.StudentUnitFlags,
    ];

    public async Task ReloadAsync(CancellationToken cancellationToken = default)
    {
        var stamp = await ListChangeStamps.ForAsync(_store, ReloadLists, cancellationToken).ConfigureAwait(false);
        if (stamp is not null && stamp == _loadedStamp && LastLoadError is null && _agreements is not null) return;
        LastLoadError = null;
        using var gate = new SemaphoreSlim(4);
        async Task<IReadOnlyList<IReadOnlyDictionary<string, object?>>> Load(string title, bool required = false)
        {
            await gate.WaitAsync(cancellationToken).ConfigureAwait(false);
            try { return await SafeGet(title, cancellationToken, required).ConfigureAwait(false); }
            finally { gate.Release(); }
        }
        var agreements = Load(SharePointSchema.AgreementsDetails, required: true);
        var logs = Load(SharePointSchema.StudentLogs);
        var resits = Load(SharePointSchema.ElectricalResit);
        var employment = Load(SharePointSchema.StudentEmploymentStatus);
        var updates = Load(SharePointSchema.Updates);
        var extra = Load(SharePointSchema.StudentUnitFlags);
        await Task.WhenAll(agreements, logs, resits, employment, updates, extra).ConfigureAwait(false);
        _agreements = await agreements.ConfigureAwait(false);
        _logs = await logs.ConfigureAwait(false);
        _resits = await resits.ConfigureAwait(false);
        _employment = await employment.ConfigureAwait(false);
        _updates = await updates.ConfigureAwait(false);
        _extraFlags = await extra.ConfigureAwait(false);
        StudentDatabaseDate = ReadDate(_updates, "StudentDatabaseDate");
        UnitsDatabaseDate = ReadDate(_updates, "DatabaseUpdateDate");
        BuildIndex();
        if (LastLoadError is null)
        {
            var after = await ListChangeStamps.ForAsync(_store, ReloadLists, cancellationToken).ConfigureAwait(false);
            if (after == stamp) _loadedStamp = stamp;
        }
    }

    // 3.0.0 AE: every list indexed once by normalised student ID, so GetProfile is a lookup instead of five scans per student.
    // The first row for an ID wins, the same as the old FirstOrDefault scans.
    private Dictionary<string, IReadOnlyDictionary<string, object?>> _agreementById = new(), _logById = new(), _extraById = new(), _employmentById = new();
    private Dictionary<string, List<IReadOnlyDictionary<string, object?>>> _resitsById = new();

    private void BuildIndex()
    {
        static Dictionary<string, IReadOnlyDictionary<string, object?>> First(IEnumerable<IReadOnlyDictionary<string, object?>>? rows, params string[] fields)
        {
            var d = new Dictionary<string, IReadOnlyDictionary<string, object?>>(StringComparer.Ordinal);
            foreach (var r in rows ?? [])
                foreach (var f in fields)
                {
                    var id = StudentId.Normalize(Text(r, f));
                    if (id.Length > 0 || fields.Length == 1) d.TryAdd(id, r);
                }
            return d;
        }
        _agreementById = First(_agreements, "Student ID");
        _logById = First(_logs, "Student ID");
        _extraById = First(_extraFlags, "Student ID");
        _employmentById = First(_employment, "StudentID", "Student ID");
        _resitsById = (_resits ?? []).GroupBy(r => StudentId.Normalize(Text(r, "Student ID")), StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.ToList(), StringComparer.Ordinal);
    }

    /// <summary>3.0.0 AE: the SAR_ElectricalResit rows read by <see cref="ReloadAsync"/>, so pages reuse them instead of reading the list again.</summary>
    public IReadOnlyList<IReadOnlyDictionary<string, object?>> ResitRows => _resits ?? Array.Empty<IReadOnlyDictionary<string, object?>>();

    public IReadOnlyList<string> BlockGroups()
    {
        return (_agreements ?? Array.Empty<IReadOnlyDictionary<string, object?>>())
            .Select(r => Text(r, "Block Group Code"))
            .Where(s => s.Length > 0)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(s => s, NaturalSortComparer.Instance)
            .ToArray();
    }

    /// <summary>On a live site, Connected is only shown when the Agreements list loaded and has at least one real block group.
    /// The built-in test student group is never treated as live data. Sample mode keeps LastLoadError only.</summary>
    public const string NoImportedBlockGroups =
        "No block groups were found in the Agreements student list. Import the Agreements Monitoring file from the owner console, then Retry.";

    public IReadOnlyList<string> LiveBlockGroups() =>
        BlockGroups().Where(g => !FrankTestStudent.IsTestStudent(null, g)).ToList();

    /// <summary>2.0.0 (Frank, 17 Nov 2026 6:28pm): the "Select BlockGroup/Class Name" list. UEE30820_TEST is a permanent test block group:
    /// it is always listed (live and SAMPLE, SQL Server and SharePoint), after the real groups, never filtered out as old, inactive or
    /// without students. It still does not count as a real group for the Connected status (see <see cref="LiveBlockGroups"/>).</summary>
    public IReadOnlyList<string> PickerBlockGroups() => [.. LiveBlockGroups(), FrankTestStudent.BlockGroupCode];

    public string? LiveRosterError(bool isLive)
    {
        if (!string.IsNullOrWhiteSpace(LastLoadError)) return LastLoadError;
        if (isLive && LiveBlockGroups().Count == 0) return NoImportedBlockGroups;
        return null;
    }


    /// <summary>4.0.0 #42: one row per student for the resit student number check (ID, names, block group, personal email).</summary>
    public IReadOnlyList<(string StudentId, string GivenName, string FamilyName, string BlockGroupCode, string PersonalEmail)> StudentRows() =>
        (_agreements ?? Array.Empty<IReadOnlyDictionary<string, object?>>())
            .Select(r => (StudentId.Normalize(Text(r, "Student ID")), Text(r, "Student Given Name"), Text(r, "Student Family Name"), Text(r, "Block Group Code"), Text(r, "Student Personal Email")))
            .Where(r => r.Item1.Length > 0).GroupBy(r => r.Item1).Select(g => g.First()).ToList();

    /// <summary>4.0.0 #32: every agreement row, duplicates included.</summary>
    public IReadOnlyList<AgreementRow> AgreementRows() =>
        (_agreements ?? Array.Empty<IReadOnlyDictionary<string, object?>>()).Select(r => new AgreementRow(StudentId.Normalize(Text(r, "Student ID")), Text(r, "Student Given Name"), Text(r, "Student Family Name"),
            Text(r, "Block Group Code"), Text(r, "Course"), Text(r, "Employer Name"), Text(r, "Agreement Status"),
            TryDate(r, "Epsilon Start Date", out var s) ? s : null, TryDate(r, "Epsilon End Date", out var e) ? e : null, TryDate(r, "Actual End Date", out var a) ? a : null)).ToList();

    public IReadOnlyList<StudentListItem> StudentsInBlock(string blockGroup)
    {
        return (_agreements ?? Array.Empty<IReadOnlyDictionary<string, object?>>())
            .Where(r => string.Equals(Text(r, "Block Group Code"), blockGroup, StringComparison.OrdinalIgnoreCase))
            .Select(ToListItem)
            .OrderBy(s => s.StudentId, NaturalSortComparer.Instance)
            .ThenBy(s => s.FamilyName, StringComparer.OrdinalIgnoreCase)
            .ThenBy(s => s.GivenName, StringComparer.OrdinalIgnoreCase)
            .ToArray();
    }

    public IReadOnlyList<StudentListItem> SearchByStudentId(string rawId)
    {
        var needle = StudentId.Normalize(rawId);
        if (needle.Length == 0) return Array.Empty<StudentListItem>();
        return (_agreements ?? Array.Empty<IReadOnlyDictionary<string, object?>>())
            .Where(r =>
            {
                var sid = StudentId.Normalize(Text(r, "Student ID"));
                return sid == needle || sid.Contains(needle, StringComparison.OrdinalIgnoreCase);
            })
            .Select(ToListItem)
            .ToArray();
    }

    /// <summary>14 Dec 2026 (Mockup A): the one Search student box. Matches the Student ID, first name, surname or email of the Agreements list.</summary>
    public StudentSearch.Result SearchStudents(string? query, int max = StudentSearch.MaxShown) =>
        StudentSearch.Search(_agreements ?? Array.Empty<IReadOnlyDictionary<string, object?>>(), query, max);

    public StudentProfile? GetProfile(string studentId)
    {
        var sid = StudentId.Normalize(studentId);
        if (!_agreementById.TryGetValue(sid, out var agreement)) return null;

        var log = _logById.GetValueOrDefault(sid);
        var flags = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        foreach (var code in SharePointSchema.UnitCodes)
        {
            object? flag = null;
            log?.TryGetValue(code, out flag);
            flags[code] = StudentId.IsTruthyFlag(flag);
        }
        // test18: ticks for units of other qualifications (not StudentLogs columns).
        var extra = _extraById.GetValueOrDefault(sid);
        if (extra is not null)
            foreach (var pair in StudentUnitFlagsStore.Parse(Text(extra, StudentUnitFlagsStore.FlagsField)))
                if (!flags.ContainsKey(pair.Key))
                    flags[pair.Key] = pair.Value;

        // 7.0.0 (Frank Offer): every booked resit, upcoming and passed (was one booking, shown even after its date).
        var resits = ResitReminders.For(_resitsById.TryGetValue(sid, out var mine) ? mine : [], sid, Today());
        var resitLabel = ResitReminders.Banner(resits);

        var employment = _employmentById.GetValueOrDefault(sid);

        return new StudentProfile
        {
            StudentId = sid,
            GivenName = Text(agreement, "Student Given Name"),
            FamilyName = Text(agreement, "Student Family Name"),
            PersonalEmail = Text(agreement, "Student Personal Email"),
            Mobile = FormatMobile(Get(agreement, "Student Personal Mobile")),
            Address = log is null ? "" : Text(log, "StudentAddress"),
            EmployerGivenName = Text(agreement, "Employer Given Name"),
            EmployerSurname = Text(agreement, "Employer Surname"),
            EmployerName = Text(agreement, "Employer Name"),
            EmployerEmail = Text(agreement, "Employer Email"),
            BlockGroupCode = Text(agreement, "Block Group Code"),
            ApprenticeshipClientId = Text(agreement, "Apprenticeship Client ID"),
            Course = Text(agreement, "Course"),
            CourseTitle = Text(agreement, "Course Title"),
            CourseLocation = Text(agreement, "Course Location"),
            Absent = IntVal(log, "Absent"),
            LateArrival = IntVal(log, "Late Arrival"),
            EarlyDeparture = IntVal(log, "Early Departure"),
            YearlyAbsent = IntVal(log, "Yearly_Absent"),
            YearlyLateArrival = IntVal(log, "Yearly_Late_Arrival"),
            YearlyEarlyDeparture = IntVal(log, "Yearly_Early_Departure"),
            UnitFlags = flags,
            ResitLabel = resitLabel,
            Resits = resits,
            EmploymentStatus = employment is null ? null : Text(employment, "EmploymentStatus"),
            DateOfUnemployment = employment is not null && TryDate(employment, "DateofUnemployment", out var u) ? u : null,
            LastStudentReportDate = log is not null && TryDate(log, "LastStudentReportDate", out var last) ? last : null,
            EmployerContactPhone = Text(agreement, "Employer Contact Phone"),
            EmployerAbn = Text(agreement, "Employer ABN"),
            AgreementStatus = Text(agreement, "Agreement Status"),
            EpsilonStartDate = TryDate(agreement, "Epsilon Start Date", out var es) ? es : null,
            EpsilonEndDate = TryDate(agreement, "Epsilon End Date", out var ee) ? ee : null,
            ActualEndDate = TryDate(agreement, "Actual End Date", out var ae) ? ae : null,
            NumberUnitsCompleted = Text(agreement, "Number Units Completed"),
            CourseHoursCompleted = Text(agreement, "Course Hours Completed"),
            AgreementsDropOffDate = AgreementsRetention.ReadDropOff(agreement),
        };
    }

    public static string FormatMobile(object? raw)
    {
        if (raw is null) return "";
        var digits = new string((raw.ToString() ?? "").Where(char.IsDigit).ToArray());
        if (digits.Length == 9) digits = "0" + digits;
        return digits.Length == 0 ? raw.ToString() ?? "" : digits;
    }

    private async Task<IReadOnlyList<IReadOnlyDictionary<string, object?>>> SafeGet(string title, CancellationToken ct, bool required = false)
    {
        try
        {
            if (!await _store.ExistsAsync(title, ct).ConfigureAwait(false))
            {
                if (required)
                    LastLoadError ??= "The student list '" + title + "' was not found on this SharePoint site. Use Settings, Data connection, Set up SharePoint if it is missing, then Retry.";
                return Array.Empty<IReadOnlyDictionary<string, object?>>();
            }
            return await _store.GetItemsAsync(title, ct).ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            if (required)
                LastLoadError ??= "Could not read the student list '" + title + "'. " + Friendly(ex);
            return Array.Empty<IReadOnlyDictionary<string, object?>>();
        }
    }

    static string Friendly(Exception ex)
    {
        var m = (ex.Message ?? "").Trim();
        if (m.Length == 0) return "The site could not be reached.";
        if (m.Length > 180) m = m[..180].Trim() + "…";
        return m;
    }

    private static StudentListItem ToListItem(IReadOnlyDictionary<string, object?> row) => new()
    {
        StudentId = StudentId.Normalize(Text(row, "Student ID")),
        GivenName = Text(row, "Student Given Name"),
        FamilyName = Text(row, "Student Family Name"),
        Email = Text(row, "Student Personal Email"),
        BlockGroupCode = Text(row, "Block Group Code")
    };

    private static string Text(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) && value is not null ? value.ToString()?.Trim() ?? "" : "";

    private static object? Get(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) ? value : null;

    private static int IntVal(IReadOnlyDictionary<string, object?>? row, string key)
    {
        if (row is null || !row.TryGetValue(key, out var value) || value is null) return 0;
        if (value is int i) return i;
        if (value is long l) return (int)l;
        if (value is double d) return (int)d;
        int.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture), out var n);
        return n;
    }

    private static bool TryDate(IReadOnlyDictionary<string, object?> row, string key, out DateTime date)
    {
        date = default;
        if (!row.TryGetValue(key, out var value) || value is null) return false;
        if (value is DateTime dt) { date = dt; return true; }
        return AustralianDate.TryParse(value, out date);
    }

    private static DateTime? ReadDate(IReadOnlyList<IReadOnlyDictionary<string, object?>>? updates, string key)
    {
        var row = updates?.FirstOrDefault();
        if (row is null) return null;
        return TryDate(row, key, out var date) ? date : null;
    }
}
