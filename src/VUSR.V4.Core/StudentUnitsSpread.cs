namespace VUSR.SharePoint.Core;

/// <summary>6.0.0 full width: the Student Unit Report fills the page across at 100% scaling. Its 1415 DIP design is not redrawn and no text
/// is shrunk. Centred rows and Close keep their size and their centre moves with the page. Each unit column (the tick, Experience % and
/// Demonstration %) keeps one left edge and the design gap between those three, so a long unit name does not sit further right than a short
/// one and the two percentages stay beside the tick. The right-hand column moves across the spare width, far enough to clear the left-hand
/// labels and never so far that a label runs off the page. Below the design width (factor 1) nothing moves and the page scrolls sideways.</summary>
public static class StudentUnitsSpread
{
    /// <summary>Design left of the Demonstration heading above the left-hand percentages (the score itself is <see cref="StudentUnitsLayoutPlanner.LeftDemoX"/>).</summary>
    public const int LeftDemoHeadingX = 90;
    /// <summary>Design left of the Demonstration heading above the right-hand percentages.</summary>
    public const int RightDemoHeadingX = 750;
    /// <summary>Gap, in DIP, kept between the left-hand labels and the right-hand column, and between that column and the page edge.</summary>
    public const int ColumnGap = 12;

    /// <summary>Page width in pixels over the design width at this scale, at least 1.</summary>
    public static double Factor(int pageWidthPx, double dpiScale)
    {
        if (dpiScale <= 0 || double.IsNaN(dpiScale)) dpiScale = 1;
        return pageWidthPx <= 0 ? 1.0 : Math.Max(1.0, pageWidthPx / (StudentUnitsInlineFit.DesignWidth * dpiScale));
    }

    /// <summary>True when this design left is the left-hand tick, an Experience or Demonstration percentage, or one of those headings.</summary>
    public static bool IsLeftColumn(double designX) =>
        Matches(designX, StudentUnitsLayoutPlanner.LeftExpX) || Matches(designX, LeftDemoHeadingX)
        || Matches(designX, StudentUnitsLayoutPlanner.LeftDemoX) || Matches(designX, StudentUnitsLayoutPlanner.LeftBoxX);

    /// <summary>True when this design left is the right-hand tick, an Experience or Demonstration percentage, or one of those headings.</summary>
    public static bool IsRightColumn(double designX) =>
        Matches(designX, StudentUnitsLayoutPlanner.RightExpX) || Matches(designX, RightDemoHeadingX)
        || Matches(designX, StudentUnitsLayoutPlanner.RightDemoX) || Matches(designX, StudentUnitsLayoutPlanner.RightBoxX);

    static bool Matches(double designX, int columnX) => !double.IsNaN(designX) && Math.Abs(designX - columnX) <= 0.51;

    /// <summary>How far the right-hand column's anchor moves when nothing else limits it, in pixels. Zero at factor 1.</summary>
    public static int NaturalRightShift(double dpiScale, double factor)
    {
        if (dpiScale <= 0 || double.IsNaN(dpiScale)) dpiScale = 1;
        if (double.IsNaN(factor) || factor <= 1.0000001) return 0;
        return Math.Max(0, (int)Math.Round(StudentUnitsLayoutPlanner.RightExpX * dpiScale * (factor - 1.0), MidpointRounding.AwayFromZero));
    }

    /// <summary>How far the whole right-hand unit column moves, in pixels. <paramref name="rightExtentPx"/> is the furthest right edge of that
    /// column at shift 0 (design left times the scale, plus the control width). <paramref name="leftExtentPx"/> is the same for the left-hand
    /// column, or 0 when it is not known. The result clears the left-hand labels when the page has room, and never pushes the right-hand labels
    /// past the page.</summary>
    public static int RightShift(int pageWidthPx, double dpiScale, double factor, int rightExtentPx, int leftExtentPx = 0)
    {
        if (dpiScale <= 0 || double.IsNaN(dpiScale)) dpiScale = 1;
        if (double.IsNaN(factor) || factor <= 1.0000001 || pageWidthPx <= 0) return 0;
        var margin = (int)Math.Round(ColumnGap * dpiScale, MidpointRounding.AwayFromZero);
        var rightLeft = (int)Math.Round(StudentUnitsLayoutPlanner.RightExpX * dpiScale, MidpointRounding.AwayFromZero);
        var clear = leftExtentPx > 0 ? Math.Max(0, leftExtentPx + margin - rightLeft) : 0;
        var cap = pageWidthPx - margin - Math.Max(0, rightExtentPx);
        if (cap < 0) cap = 0;
        return Math.Min(Math.Max(NaturalRightShift(dpiScale, factor), clear), cap);
    }

    /// <summary>The left edge in pixels. A unit-column control keeps its design left (the right-hand column then adds <see cref="NaturalRightShift"/>).
    /// Anything else keeps its design place at factor 1 and otherwise moves so its centre stays in proportion to the page.</summary>
    public static int Left(double designX, int widthPx, double dpiScale, double factor)
        => Left(designX, widthPx, dpiScale, factor, NaturalRightShift(dpiScale, factor));

    /// <summary>The same place as <see cref="Left(double, int, double, double)"/>, with the right-hand column moved by <paramref name="rightShift"/>
    /// pixels (the capped shift from <see cref="RightShift"/>). The shift is ignored at factor 1, so a page that scrolls sideways keeps the design.</summary>
    public static int Left(double designX, int widthPx, double dpiScale, double factor, int rightShift)
    {
        if (dpiScale <= 0 || double.IsNaN(dpiScale)) dpiScale = 1;
        if (double.IsNaN(factor) || factor < 1) factor = 1;
        var start = (int)Math.Round(designX * dpiScale, MidpointRounding.AwayFromZero);
        if (IsLeftColumn(designX)) return start;
        if (IsRightColumn(designX)) return start + (factor <= 1.0000001 ? 0 : Math.Max(0, rightShift));
        if (factor <= 1.0000001) return start;
        return (int)Math.Round((start + widthPx / 2.0) * factor - widthPx / 2.0, MidpointRounding.AwayFromZero);
    }
}
