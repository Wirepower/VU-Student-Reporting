namespace VUSR.SharePoint.Core;

/// <summary>Where one unit's tick box and Experience / Demonstration labels go on the Student Units form.</summary>
public sealed record UnitSlot(string Code, string Text, int BoxX, int BoxY, int ExpX, int ExpY, int DemoX, int DemoY)
{
    public const int ScoreWidth = 55;
    public const int ScoreHeight = 19;
}

/// <summary>The Student Units unit area: slots, whether the right-hand headings show, and how far the lower panel moves.</summary>
public sealed class StudentUnitsLayoutPlan
{
    public IReadOnlyList<UnitSlot> Slots { get; init; } = Array.Empty<UnitSlot>();
    public bool IsLegacyUee30820 { get; init; }
    public bool ShowRightHeadings { get; init; }
    /// <summary>Pixels (at 96 DPI) to move the address / Authority panel and buttons down. 0 for UEE30820.</summary>
    public int LowerPanelShift { get; init; }
    /// <summary>Form client height (96 DPI). 1006 for UEE30820, same as test17.</summary>
    public int ClientHeight { get; init; } = StudentUnitsLayoutPlanner.LegacyClientHeight;
}

/// <summary>
/// test18: builds the Student Units unit area for a qualification. UEE30820 (the 29 test17 units) uses the fixed V3.2
/// positions and checkbox wording exactly as in test17. Other qualifications get two columns at the same x positions;
/// rows tighten (down to 21 px) to fit up to 34 units without moving anything, and beyond that the lower panel moves down.
/// </summary>
public static class StudentUnitsLayoutPlanner
{
    public const int LegacyClientHeight = 1006;
    /// <summary>4.0.0 (Frank, 6 Dec 2026 10:52am): 8 px lower than the original 362, so there is a clear gap under the Experience /
    /// Demonstration headings (the first scores used to sit on the heading text).</summary>
    public const int UnitRowDown = 8;
    public const int FirstRowY = 362 + UnitRowDown;
    /// <summary>Last y a unit row may start at before it reaches the address label (753).</summary>
    public const int LastRowY = 716 + UnitRowDown;
    public const int LegacyPitch = 25;
    public const int MinPitch = 21;
    public const int LeftBoxX = 172, LeftExpX = 21, LeftDemoX = 96;
    public const int RightBoxX = 829, RightExpX = 681, RightDemoX = 759;

    /// <summary>The V3.2 / test17 UEE30820 slots (positions and wording copied from the test17 layout).</summary>
    public static readonly IReadOnlyList<UnitSlot> LegacySlots = new UnitSlot[]
    {
        new("UEEEL0009", "UEEEL0009 - Evaluate and modify low voltage lighting circuits, equipment and controls", 829, 362, 681, 362, 759, 361),
        new("UEECO0023", "UEECO0023 - Participate in electrical work and competency development activities", 172, 363, 21, 362, 96, 362),
        new("UEEEL0010", "UEEEL0010 - Evaluate and modify low voltage socket outlets circuits", 829, 387, 681, 387, 759, 386),
        new("UEECD0007", "UEECD0007 - Apply work health and safety regulations,codes and practices in the workplace", 172, 388, 21, 387, 96, 387),
        new("UEEDV0005", "UEEDV0005 - Install and maintain cabling for multiple access to telecommunication services", 829, 412, 681, 412, 759, 411),
        new("UEECD0019", "UEECD0019 - Fabricate, assemble and dismantle utilities industry components", 172, 413, 21, 412, 96, 412),
        new("UEEDV0008", "UEEDV0008 - Install, modify and verify coaxial for multiple access telecommunication services", 829, 437, 681, 437, 759, 436),
        new("UEECD0020", "UEECD0020 - Fix and secure electrotechnology equipment", 172, 438, 21, 437, 96, 437),
        new("UEEEL0003", "UEEEL0003 - Arrange circuits, control and protection for electrical installations", 829, 462, 681, 462, 759, 461),
        new("UEECD0051", "UEECD0051 - Use drawings, diagrams, schedules, standards, codes and specifications", 172, 463, 21, 462, 96, 462),
        new("UEEEL0018", "UEEEL0018 - Select wiring systems and select cables for low voltage electrical installations", 829, 487, 681, 487, 759, 486),
        new("UEECD0046", "UEECD0046 - Solve problems in single path circuits", 172, 488, 21, 487, 96, 487),
        new("UEEEL0005", "UEEEL0005 - Develop and connect electrical control circuits", 829, 512, 681, 512, 759, 511),
        new("UEECD0044", "UEECD0044 - Solve problems in multiple path circuits", 172, 513, 21, 512, 96, 512),
        new("UEECD0016", "UEECD0016 - Document and apply measures to control WHS risks associated with electrotechnology", 829, 537, 681, 537, 759, 536),
        new("UEEEL0021", "UEEEL0021 - Solve problems in magnetic and electromagnetic devices", 172, 538, 21, 537, 96, 537),
        new("UEEEL0047", "UEEEL0047 - Identify, shutdown and restart systems with alternate supplies", 829, 562, 681, 562, 759, 561),
        new("UEEEL0019", "UEEEL0019 - Solve problems in direct current (DC) machines", 172, 563, 21, 562, 96, 562),
        new("HLTAID009", "HLTAID009 - Provide cardiopulmonary resuscitation", 829, 587, 681, 587, 759, 586),
        new("UEERE0001", "UEERE0001 - Apply enviromentally and sustainable procecedures in the energy sector", 172, 588, 21, 587, 96, 587),
        new("UETDRRF004", "UETDRRF004 - Perform rescue from live LV panel", 829, 612, 681, 612, 759, 611),
        new("UEEEL0023", "UEEEL0023 - Terminate cables, cords and accessories for low voltage circuits", 172, 613, 21, 612, 96, 612),
        new("UEEEL0014", "UEEEL0014 - Isolate, test and troubleshoot low voltage electrical circuits", 829, 637, 681, 637, 759, 636),
        new("UEEEL0020", "UEEEL0020 - Solve problems in low voltage AC circuits", 172, 638, 21, 637, 96, 637),
        new("UEEEL0012", "UEEEL0012 - Install low voltage wiring, appliances, switchgear and assocaited accessories", 829, 662, 681, 662, 759, 661),
        new("UEEEL0025", "UEEEL0025 - Test and connect transformers", 172, 663, 21, 662, 96, 662),
        new("UEEEL0039", "UEEEL0039 - Design, install and verify compliance and functionality of general electrical installations", 829, 687, 681, 687, 759, 686),
        new("UEEEL0024", "UEEEL0024 - Test and connect alternative current (AC) rotating machines", 172, 691, 21, 690, 96, 690),
        new("UEEEL0008", "UEEEL0008 - Evaluate and modify low voltage heating equipment and controls", 172, 716, 21, 715, 96, 715),
    };

    public static StudentUnitsLayoutPlan Build(QualificationDefinition? qualification)
    {
        var q = qualification ?? Qualifications.Uee30820;
        if (Qualifications.UsesLegacyUee30820Layout(q))
        {
            var builtInTitles = BuiltInDefaults.Units.ToDictionary(u => u.Code, u => u.Title, StringComparer.OrdinalIgnoreCase);
            var titles = q.Units.ToDictionary(u => u.Code, u => u.Title, StringComparer.OrdinalIgnoreCase);
            // A title edited in Settings, Qualifications replaces the V3.2 checkbox wording; unchanged titles keep it.
            var slots = LegacySlots.Select(s =>
            {
                titles.TryGetValue(s.Code, out var title);
                builtInTitles.TryGetValue(s.Code, out var builtIn);
                var edited = !string.IsNullOrWhiteSpace(title) &&
                             !string.Equals((title ?? "").Trim(), (builtIn ?? "").Trim(), StringComparison.Ordinal);
                var slot = edited ? s with { Text = s.Code + " - " + title!.Trim() } : s;
                return slot with { BoxY = slot.BoxY + UnitRowDown, ExpY = slot.ExpY + UnitRowDown, DemoY = slot.DemoY + UnitRowDown };
            }).ToArray();
            return new StudentUnitsLayoutPlan
            {
                Slots = slots,
                IsLegacyUee30820 = true,
                ShowRightHeadings = true,
                LowerPanelShift = 0,
                ClientHeight = LegacyClientHeight
            };
        }

        var units = q.Units;
        var leftRows = (units.Count + 1) / 2;
        var pitch = LegacyPitch;
        if (leftRows > 1)
        {
            var fit = (LastRowY - FirstRowY) / (leftRows - 1);
            pitch = Math.Max(MinPitch, Math.Min(LegacyPitch, fit));
        }
        var list = new List<UnitSlot>();
        for (var i = 0; i < units.Count; i++)
        {
            var right = i >= leftRows;
            var row = right ? i - leftRows : i;
            var y = FirstRowY + row * pitch;
            var u = units[i];
            var text = string.IsNullOrWhiteSpace(u.Title) ? u.Code : u.Code + " - " + u.Title;
            list.Add(right
                ? new UnitSlot(u.Code, text, RightBoxX, y, RightExpX, y, RightDemoX, y)
                : new UnitSlot(u.Code, text, LeftBoxX, y, LeftExpX, y, LeftDemoX, y));
        }
        var lastY = leftRows == 0 ? FirstRowY : FirstRowY + (leftRows - 1) * pitch;
        var shift = Math.Max(0, lastY - LastRowY);
        return new StudentUnitsLayoutPlan
        {
            Slots = list,
            IsLegacyUee30820 = false,
            ShowRightHeadings = units.Count > leftRows,
            LowerPanelShift = shift,
            ClientHeight = LegacyClientHeight + shift
        };
    }

    /// <summary>Largest unit count that fits without moving the lower panel (two columns at the minimum row pitch).</summary>
    public static int MaxUnitsWithoutShift => 2 * ((LastRowY - FirstRowY) / MinPitch + 1);
}
