using FreeSlate.Text;

namespace FreeSlate.Pptx.Charts;

// Where the texts of charts lie in Excel's window (measured in pictures of it at 75, 100, 130 and 200 %).
sealed partial class ChartRenderer
{
    /// <summary>How many groups turned about a point (Turned) what is drawn now lies in: only letters outside of them lie on the pixels of a screen.</summary>
    int turns;

    /// <summary>The beginning of a group turned clockwise by degrees about a point, which everything in it counts from.</summary>
    string Turned(double x, double y, double degrees)
    {
        turns++;
        return $"<g transform=\"translate({Px(x)} {Px(y)}) rotate({Units.Css(degrees)})\">";
    }

    /// <summary>The end of such a group.</summary>
    string Upright()
    {
        turns--;
        return "</g>";
    }

    /// <summary>
    /// The baseline of a line of letters in Excel's window: the top of the line lies on the pixel next to it, and the ascent of its font counts whole pixels from there
    /// (every one of 4,000 texts of 60 charts; the baseline rounded by itself is off for one in three). Along the line the letters stand where their advances put them,
    /// between the pixels, too.
    /// </summary>
    /// <param name="baseline">Where it lies in truth, in points.</param>
    /// <param name="ascent">How far the line reaches above it, in points.</param>
    double OnScreen(double baseline, double ascent)
    {
        if (slide.Presentation is not { Excel: true, Screen: > 0 and var dots } || turns > 0)
            return baseline;
        var (pixels, from) = (PxPerPt * dots, originY * dots);
        return (Math.Floor(from + (baseline - ascent) * pixels + 0.5 + 1e-4) + Math.Floor(ascent * pixels + 0.5) - from) / pixels;
    }
}
