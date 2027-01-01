using System.Globalization;
using System.Text;
using FreeSlate.Odf;

namespace FreeSlate.Pptx;

/// <summary>
/// The ways objects move along (p:animMotion, path): letters as SVG writes them and an E at the end, in parts of the slide's width and height from where the object stands (ECMA-376 Part 1, 19.5.4).
/// </summary>
static class MotionPath
{
    /// <summary>The way for a path in points, whose first point is where the object stands.</summary>
    /// <exception cref="ArgumentException">The path leads nowhere.</exception>
    public static string Parts(string path, (double Width, double Height) slide)
    {
        var steps = OdfPath.Svg(path).Parts.SelectMany(p => p.Steps).ToList();
        if (!steps.Any(s => s.Step is OdfPath.Step.Line or OdfPath.Step.Curve))
            throw new ArgumentException("The path leads nowhere.", nameof(path));
        var from = steps.First(s => s.Points.Length >= 2).Points;
        var (x, y) = (from[0], from[1]);
        return Written(steps, (at, across) => Math.Round((at - (across ? x : y)) / (across ? slide.Width : slide.Height), 5)) + (steps[^1].Step == OdfPath.Step.Close ? "" : " E");
    }

    /// <summary>A way as a path in points.</summary>
    public static string Points(string way, (double Width, double Height) slide)
    {
        // The E that ends it is no letter of SVG's.
        var words = way.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Where(w => w is not ("E" or "e"));
        try
        {
            return Written(OdfPath.Svg(string.Join(' ', words)).Parts.SelectMany(p => p.Steps), (at, across) => Math.Round(at * (across ? slide.Width : slide.Height), 2));
        }
        catch (Exception e) when (e is FormatException or ArgumentException)
        {
            return "";
        }
    }

    static string Written(IEnumerable<(OdfPath.Step Step, double[] Points)> steps, Func<double, bool, double> place)
    {
        var text = new StringBuilder();
        foreach (var (step, points) in steps)
        {
            if (text.Length > 0)
                text.Append(' ');
            text.Append(step switch { OdfPath.Step.Move => 'M', OdfPath.Step.Curve => 'C', OdfPath.Step.Close => 'Z', _ => 'L' });
            if (step == OdfPath.Step.Close)
                continue;
            for (var i = 0; i < points.Length; i++)
                text.Append(' ').Append((place(points[i], i % 2 == 0) + 0.0).ToString("0.#####", CultureInfo.InvariantCulture));
        }
        return text.ToString();
    }
}
