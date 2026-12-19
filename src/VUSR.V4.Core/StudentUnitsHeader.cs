namespace VUSR.SharePoint.Core;

/// <summary>4.0.0 (Frank Offer, mockup student-unit-report-logo.png approved 29 Nov 2026): the Branding logo sits top left of the Student
/// Unit Report header, fitted inside 170 x 62 without stretching (centred in the box). The title "Student Unit Report" is centred across the page, in line with the Completed line and the Selected Student box,
/// in line with the Completed heading, the Selected Student box and the other centred rows,
/// and stays clear of the logo and Close.
/// With no logo there is no empty box and the title still centres, or sits at the left if the page is too narrow.</summary>
public static class StudentUnitsHeader
{
    public const int Left = 20, Top = 13, BoxWidth = 170, BoxHeight = 62, Gap = 16, TitleTop = 25;
    public const int DesignWidth = 1415, CloseLeft = 1209;

    /// <summary>The left edge that centres a box of this width on the Student Unit Report. The centre is within 0.5 px of the page centre
    /// (707.5 on the 1415-wide form).</summary>
    public static int CentreLeft(int width, int formWidth = DesignWidth) => (formWidth - width) / 2;

    /// <summary>True when the box is on the page centre line, within <paramref name="slack"/> pixels (design pixels, or device pixels once scaled).</summary>
    public static bool OnCentre(int x, int width, int formWidth = DesignWidth, double slack = 2)
        => Math.Abs((x + width / 2.0) - formWidth / 2.0) <= slack;

    /// <summary>4.0.0 (Frank Offer, mockup sr-main-logo-label.png approved 29 Nov 2026): the same Branding logo, same 170 x 62 box, on the main
    /// Student Reporting page. It sits top left of the page in the free space under Import StudentOne Reports, between Profiling API and the
    /// Amend/Assign Exemplar button (page coordinates, 96 DPI).</summary>
    public const int MainLeft = 150, MainTop = 78;

    /// <summary>Where the logo goes for a picture of this size, or null when there is no usable picture.</summary>
    public static (int X, int Y, int Width, int Height)? LogoBounds(int? pictureWidth, int? pictureHeight) => Fit(Left, Top, pictureWidth, pictureHeight);

    /// <summary>The logo on the main Student Reporting page.</summary>
    public static (int X, int Y, int Width, int Height)? MainLogoBounds(int? pictureWidth, int? pictureHeight) => Fit(MainLeft, MainTop, pictureWidth, pictureHeight);

    /// <summary>14 Dec 2026: the picture fitted inside a 170 x 62 box at any place (the full-width Student Reporting page puts it top right).</summary>
    public static (int X, int Y, int Width, int Height)? FitAt(int left, int top, int? pictureWidth, int? pictureHeight) => Fit(left, top, pictureWidth, pictureHeight);

    static (int X, int Y, int Width, int Height)? Fit(int left, int top, int? pictureWidth, int? pictureHeight)
    {
        if (pictureWidth is not > 0 || pictureHeight is not > 0) return null;
        var scale = Math.Min((double)BoxWidth / pictureWidth.Value, (double)BoxHeight / pictureHeight.Value);
        var w = Math.Max(1, (int)Math.Round(pictureWidth.Value * scale)); var h = Math.Max(1, (int)Math.Round(pictureHeight.Value * scale));
        return (left + (BoxWidth - w) / 2, top + (BoxHeight - h) / 2, w, h);
    }

    /// <summary>The left edge of the title when it sits beside the logo (or at the left when there is no logo).</summary>
    public static int TitleLeft(bool hasLogo) => hasLogo ? Left + BoxWidth + Gap : Left;

    /// <summary>Centres "Student Unit Report" across the page, in line with the Completed line and the Selected Student box.
    /// It stays to the right of the logo and to the left of Close, so it does not overlap either at narrower widths.</summary>
    public static int TitleLeftCentered(int titleWidth, bool hasLogo, int clientWidth = DesignWidth, int closeLeft = CloseLeft)
    {
        var minLeft = TitleLeft(hasLogo);
        var width = Math.Max(1, titleWidth);
        var maxLeft = closeLeft - Gap - width;
        var centered = (clientWidth - width) / 2;
        if (maxLeft < minLeft) return minLeft;
        if (centered < minLeft) return minLeft;
        if (centered > maxLeft) return maxLeft;
        return centered;
    }
}

/// <summary>4.0.0 round 2 (Frank Offer, 29 Nov 2026, "ensure no labels overlap"): where the three Student Units letter buttons go. With two buttons
/// (Generate and Email Authority to Sit, or Email Profiling Correspondence on its own) they keep their V3.2 places. When an authorised user sees all three
/// (profiling below the threshold), the 283 px buttons would sit on top of each other by 95 px and 62 px, so that one state uses three 250 px buttons 16 px apart,
/// Generate staying where it was.</summary>
public static class LetterButtonLayout
{
    public const int GenerateX = 365, ProfilingX = 553, LeaX = 774, Width = 283;
    public const int CompactWidth = 250, CompactGap = 16;

    public static (int X, int Width) Generate(bool generate, bool profiling) => generate && profiling ? (GenerateX, CompactWidth) : (GenerateX, Width);
    public static (int X, int Width) Profiling(bool generate, bool profiling) => generate && profiling ? (GenerateX + CompactWidth + CompactGap, CompactWidth) : (ProfilingX, Width);
    public static (int X, int Width) Lea(bool generate, bool profiling) => generate && profiling ? (GenerateX + 2 * (CompactWidth + CompactGap), CompactWidth) : (LeaX, Width);
}
