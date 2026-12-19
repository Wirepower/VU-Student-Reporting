namespace VUSR.SharePoint.Core;

/// <summary>
/// Multi-select on Teacher Home: one or more students in the current block can be ticked.
/// The Selected Student panel (and Units, counters, etc.) follows the focused ticked
/// student, or the first ticked student when none is focused. Submit emails every ticked student.
/// </summary>
public static class StudentSelection
{
    public static T? Current<T>(IReadOnlyList<T> ticked, string? focusedId, Func<T, string> id)
    {
        if (ticked is null || ticked.Count == 0) return default;
        if (!string.IsNullOrWhiteSpace(focusedId))
        {
            var match = ticked.FirstOrDefault(item => string.Equals(id(item), focusedId, StringComparison.OrdinalIgnoreCase));
            if (match is not null) return match;
        }
        return ticked[0];
    }

    public static IReadOnlyList<T> Recipients<T>(IReadOnlyList<T> ticked) =>
        ticked is null || ticked.Count == 0 ? Array.Empty<T>() : ticked.ToList();

    public static string Summary(IReadOnlyList<string> displayTexts)
    {
        if (displayTexts is null || displayTexts.Count == 0) return "";
        if (displayTexts.Count == 1) return displayTexts[0];
        return displayTexts[0] + "  (+" + (displayTexts.Count - 1) + " more)";
    }

    public static string Label(StudentProfile student) =>
        (student.StudentId + " - " + student.GivenName + " " + student.FamilyName).Trim();
}

/// <summary>One Outlook draft per ticked student (Display only), with that student's details.</summary>
public sealed class NoticeBatchItem
{
    public required StudentProfile Student { get; init; }
    public required ComposeResult Compose { get; init; }
    public string Label => StudentSelection.Label(Student);
}

public static class NoticeBatch
{
    public static IReadOnlyList<NoticeBatchItem> ComposeEach(
        IReadOnlyList<StudentProfile> students,
        NoticeInput input,
        string? templateBody,
        EmailSettingsAddresses addresses,
        EmailSignatureChoice signature,
        Func<StudentProfile, DateTime?> lastReportDate,
        string? templateCc = null,
        Func<StudentProfile, string?>? unitsRequiringImprovement = null)
    {
        var items = new List<NoticeBatchItem>();
        foreach (var student in StudentSelection.Recipients(students))
        {
            items.Add(new NoticeBatchItem
            {
                Student = student,
                Compose = EmailComposer.Compose(
                    student, input, templateBody, addresses, signature, lastReportDate(student), templateCc,
                    unitsRequiringImprovement?.Invoke(student))
            });
        }
        return items;
    }

    public static IReadOnlyList<NoticeBatchItem> Failures(IEnumerable<NoticeBatchItem> items) =>
        items.Where(item => !item.Compose.Succeeded).ToList();

    public static string FormatFailures(IEnumerable<NoticeBatchItem> failures)
    {
        var lines = new List<string> { "Submit could not be completed for every selected student:" };
        foreach (var item in failures)
            lines.Add(" - " + item.Label + ": " + (string.IsNullOrWhiteSpace(item.Compose.Message) ? "The notice could not be built." : item.Compose.Message));
        return string.Join(Environment.NewLine, lines);
    }
}


/// <summary>
/// Immutable Teacher Home student-pick state. A block change always focuses and ticks
/// the first student (V3.2). Ticking a checkbox adds that student for bulk email.
/// Clicking a name (or pressing Enter) selects only that student and clears other ticks.
/// The last ticked student cannot be cleared by unticking.
/// </summary>
public sealed class StudentPickState
{
    public string BlockCode { get; }
    public IReadOnlyList<StudentListItem> Students { get; }
    public IReadOnlyList<string> CheckedIds { get; }
    public string? FocusedId { get; }

    public static StudentPickState Empty { get; } = new("", Array.Empty<StudentListItem>(), Array.Empty<string>(), null);

    private StudentPickState(string blockCode, IReadOnlyList<StudentListItem> students, IReadOnlyList<string> checkedIds, string? focusedId)
    {
        BlockCode = blockCode ?? "";
        Students = students ?? Array.Empty<StudentListItem>();
        var allowed = new HashSet<string>(Students.Select(s => s.StudentId), StringComparer.OrdinalIgnoreCase);
        CheckedIds = (checkedIds ?? Array.Empty<string>()).Where(allowed.Contains).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        FocusedId = FocusedIdIfValid(focusedId, CheckedIds, Students);
    }

    public static StudentPickState ForBlock(IReadOnlyList<StudentListItem> students, string? blockCode = null)
    {
        var list = students?.ToList() ?? new List<StudentListItem>();
        if (list.Count == 0)
            return new(blockCode ?? "", list, Array.Empty<string>(), null);
        return new(blockCode ?? list[0].BlockGroupCode, list, new[] { list[0].StudentId }, list[0].StudentId);
    }

    public StudentPickState WithStudents(IReadOnlyList<StudentListItem> students, string? blockCode, bool blockChanged)
    {
        if (blockChanged || !string.Equals(BlockCode, blockCode ?? "", StringComparison.OrdinalIgnoreCase))
            return ForBlock(students, blockCode);
        var next = new StudentPickState(blockCode ?? BlockCode, students, CheckedIds, FocusedId);
        if (next.Current is null && next.Students.Count > 0)
            return ForBlock(students, blockCode ?? BlockCode);
        return next;
    }

    public StudentPickState Focus(string studentId)
    {
        if (Students.All(s => s.StudentId != studentId)) return this;
        var checkedIds = CheckedIds.Contains(studentId, StringComparer.OrdinalIgnoreCase)
            ? CheckedIds
            : CheckedIds.Append(studentId).ToList();
        return new(BlockCode, Students, checkedIds, studentId);
    }

    public StudentPickState Toggle(string studentId)
    {
        if (Students.All(s => s.StudentId != studentId)) return this;
        if (CheckedIds.Contains(studentId, StringComparer.OrdinalIgnoreCase))
        {
            if (CheckedIds.Count == 1) return this;
            var remaining = CheckedIds.Where(id => !string.Equals(id, studentId, StringComparison.OrdinalIgnoreCase)).ToList();
            var focus = string.Equals(FocusedId, studentId, StringComparison.OrdinalIgnoreCase) ? remaining[0] : FocusedId;
            return new(BlockCode, Students, remaining, focus);
        }
        return new(BlockCode, Students, CheckedIds.Append(studentId).ToList(), FocusedId);
    }

    public StudentPickState SelectOnly(string studentId)
    {
        if (Students.All(s => s.StudentId != studentId)) return this;
        return new(BlockCode, Students, new[] { studentId }, studentId);
    }

    public StudentPickState WithChecked(IEnumerable<string> checkedIds, string? focusedId)
    {
        var next = new StudentPickState(BlockCode, Students, checkedIds.ToList(), focusedId);
        if (next.CheckedIds.Count == 0 && Students.Count > 0)
            return ForBlock(Students, BlockCode);
        return next;
    }

    public StudentListItem? Current => StudentSelection.Current(Recipients, FocusedId, s => s.StudentId);

    public IReadOnlyList<StudentListItem> Recipients =>
        Students.Where(s => CheckedIds.Contains(s.StudentId, StringComparer.OrdinalIgnoreCase)).ToList();

    public int ExtraCount => Math.Max(0, CheckedIds.Count - (Current is null ? 0 : 1));

    public bool IsMulti => CheckedIds.Count > 1;

    public int SelectionCount => CheckedIds.Count;

    private static string? FocusedIdIfValid(string? focusedId, IReadOnlyList<string> checkedIds, IReadOnlyList<StudentListItem> students)
    {
        if (!string.IsNullOrWhiteSpace(focusedId) && checkedIds.Contains(focusedId, StringComparer.OrdinalIgnoreCase))
            return focusedId;
        return StudentSelection.Current(
            students.Where(s => checkedIds.Contains(s.StudentId, StringComparer.OrdinalIgnoreCase)).ToList(),
            focusedId, s => s.StudentId)?.StudentId;
    }

    public string Caption
    {
        get
        {
            if (Current is null) return "";
            if (IsMulti)
                return SelectionCount + " students ticked for bulk email — " + Current.DisplayText;
            return Current.DisplayText;
        }
    }
}

/// <summary>Result of a student-list click: a tick box changes bulk-email recipients, a name click selects only that student.</summary>
public sealed class StudentPickChange
{
    public StudentPickState Previous { get; }
    public StudentPickState State { get; }
    public bool FocusChanged { get; }
    public bool RecipientsChanged { get; }
    public bool PreventedLastUntick { get; }

    /// <summary>Teacher Home should refresh details, counters and Exemplar only when this is true.</summary>
    public bool ShouldRefreshDetails => FocusChanged;

    /// <summary>Tick or untick that does not change the focused student — update caption and Submit only.</summary>
    public bool TickOnly => !FocusChanged;

    public StudentPickChange(StudentPickState previous, StudentPickState state, bool preventedLastUntick = false)
    {
        Previous = previous ?? throw new ArgumentNullException(nameof(previous));
        State = state ?? throw new ArgumentNullException(nameof(state));
        FocusChanged = !string.Equals(previous.FocusedId, state.FocusedId, StringComparison.OrdinalIgnoreCase);
        RecipientsChanged = !IdsEqual(previous.CheckedIds, state.CheckedIds);
        PreventedLastUntick = preventedLastUntick;
    }

    private static bool IdsEqual(IReadOnlyList<string> left, IReadOnlyList<string> right)
    {
        if (left.Count != right.Count) return false;
        var set = new HashSet<string>(left, StringComparer.OrdinalIgnoreCase);
        return right.All(set.Contains);
    }
}

/// <summary>Click rules for the Teacher Home student tick-list dropdown.</summary>
public static class StudentPickEvents
{
    /// <summary>Left-edge width treated as the tick box, in pixels at the list's item height.</summary>
    public static int CheckBoxHitWidth(int itemHeight) => Math.Max(18, itemHeight);

    public static bool IsCheckBoxHit(int x, int itemHeight) =>
        x >= 0 && x < CheckBoxHitWidth(itemHeight);

    /// <summary>Click on the student's name, or press Enter: that student becomes the only selection, and any previous ticks are cleared.</summary>
    public static StudentPickChange NameClick(StudentPickState state, string studentId)
    {
        ArgumentNullException.ThrowIfNull(state);
        return new StudentPickChange(state, state.SelectOnly(studentId));
    }

    /// <summary>Click on the tick box: add or remove a recipient. The last tick cannot be cleared.</summary>
    public static StudentPickChange TickClick(StudentPickState state, string studentId)
    {
        ArgumentNullException.ThrowIfNull(state);
        var next = state.Toggle(studentId);
        var prevented = state.CheckedIds.Contains(studentId, StringComparer.OrdinalIgnoreCase)
                        && state.CheckedIds.Count == 1
                        && next.CheckedIds.Contains(studentId, StringComparer.OrdinalIgnoreCase);
        return new StudentPickChange(state, next, prevented);
    }

    /// <summary>
    /// Row index from a click Y, using the list's TopIndex so a scrolled list
    /// does not resolve to the first item. Returns -1 when the click is outside.
    /// </summary>
    public static int IndexFromY(int y, int itemHeight, int topIndex, int count, int clientHeight)
    {
        if (itemHeight <= 0 || count <= 0 || clientHeight <= 0) return -1;
        if (y < 0 || y >= clientHeight) return -1;
        var index = topIndex + y / itemHeight;
        if (index < 0 || index >= count) return -1;
        return index;
    }

    public static bool IsChecked(StudentPickState state, string studentId) =>
        state.CheckedIds.Contains(studentId, StringComparer.OrdinalIgnoreCase);

    /// <summary>True when only studentId's tick may have changed; every other row is unchanged.</summary>
    public static bool OnlyThisRowChanged(StudentPickState before, StudentPickState after, string studentId)
    {
        ArgumentNullException.ThrowIfNull(before);
        ArgumentNullException.ThrowIfNull(after);
        if (before.Students.Count != after.Students.Count) return false;
        for (var i = 0; i < before.Students.Count; i++)
        {
            if (!string.Equals(before.Students[i].StudentId, after.Students[i].StudentId, StringComparison.OrdinalIgnoreCase))
                return false;
            var id = before.Students[i].StudentId;
            if (string.Equals(id, studentId, StringComparison.OrdinalIgnoreCase)) continue;
            if (IsChecked(before, id) != IsChecked(after, id))
                return false;
        }
        return true;
    }

    /// <summary>Apply a tick only if a previous apply is not already running (click re-entrancy).</summary>
    public static StudentPickChange? TryTick(StudentPickState state, string studentId, StudentPickGate gate)
    {
        ArgumentNullException.ThrowIfNull(gate);
        if (!gate.TryBegin()) return null;
        try { return TickClick(state, studentId); }
        finally { gate.End(); }
    }

    public static StudentPickChange? TryNameClick(StudentPickState state, string studentId, StudentPickGate gate)
    {
        ArgumentNullException.ThrowIfNull(gate);
        if (!gate.TryBegin()) return null;
        try { return NameClick(state, studentId); }
        finally { gate.End(); }
    }
}

/// <summary>Prevents a tick/name click from being applied again while the list is still updating.</summary>
public sealed class StudentPickGate
{
    private int _depth;

    public bool IsBusy => _depth > 0;

    public bool TryBegin()
    {
        if (_depth > 0) return false;
        _depth++;
        return true;
    }

    public void End()
    {
        if (_depth > 0) _depth--;
    }
}
