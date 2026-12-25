using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Html;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// The shadows of bodies in space (catalog: chart.threeD). Columns, bars and pies cast one on the plane on which the box stands and on
/// nothing else, areas, lines and surfaces none: the floor at the beginning of the axis of values, of bars the wall there, under a pie
/// its lower face. It is the footprint of the body, larger by a way that grows with the blur, soft at its edge and cut off where the floor
/// ends. It is black and as dark as the shadow's color lets one see of it; that color, the shadow's distance, direction and size count for
/// nothing, those of several bodies grow together and get no darker, and seen from below there is none (measured in Excel:
/// xlsx/print/c-casts). The soft edge is made of areas within one another and stays lines on paper.
/// </summary>
public sealed partial class ChartRenderer
{
    /// <summary>How much larger than its body a shadow is on each side for a point of blur, as a share of the longest side of the box and of a pie's width.</summary>
    const double CastReach = 0.0045, PieCastReach = 0.0024;

    /// <summary>The deviation of the soft edge to that way.</summary>
    const double CastSoftness = 0.35;

    readonly Dictionary<double, double> softness = [];

    /// <summary>How many deviations out from the middle of a soft edge the darkness is only that share.</summary>
    double SoftAt(double share)
    {
        if (softness.TryGetValue(share, out var known))
            return known;
        double low = -6, high = 6;
        for (var i = 0; i < 40; i++)
        {
            var middle = (low + high) / 2;
            if ((1 - SvgPaint.Erf(middle / Math.Sqrt(2))) / 2 > share)
                low = middle;
            else
                high = middle;
        }
        return softness[share] = (low + high) / 2;
    }

    /// <summary>How dark and how far blurred the shadow is that a point's body casts; null for none.</summary>
    (double Dark, double Blur)? CastOf(ChartSeries series, int point)
    {
        if (PointEffects(series, point)?.Element(Ns.A + "outerShdw") is not { } shadow)
            return null;
        var dark = colors.ResolveChild(shadow)?.A ?? 1;
        return dark < 0.002 ? null : (dark, (double.TryParse((string?)shadow.Attribute("blurRad"), NumberStyles.Float, CultureInfo.InvariantCulture, out var blur) ? blur : 0) / 12700);
    }

    /// <summary>
    /// Shadows with their soft edge: areas within one another whose darkness adds up to the shadow's, each as far out from the footprints
    /// as its share of the darkness reaches.
    /// </summary>
    /// <param name="reach">How much larger than its body a shadow is.</param>
    /// <param name="points">How long that way is on the page at most.</param>
    /// <param name="area">The outline of equal darkness around each body for a share of it, all in the same direction.</param>
    static string SoftCast(double dark, double reach, double points, Func<double, IEnumerable<List<(double X, double Y)>>> area)
    {
        var steps = reach <= 0 ? 1 : Math.Clamp((int)Math.Ceiling(points * 2.5), 4, 18);
        var svg = new StringBuilder();
        for (var k = 0; k < steps; k++)
        {
            var outlines = string.Concat(area((k + 0.5) / steps).Where(a => a.Count > 2).Select(PathOf));
            // Over what the areas around it have covered it makes the next step.
            var alpha = 1 - (1 - dark * (k + 1) / steps) / (1 - dark * k / steps);
            if (outlines.Length > 0)
                svg.Append($"<path d=\"{outlines}\" fill=\"#000000\" fill-opacity=\"{Units.Css4(alpha)}\"/>");
        }
        return svg.ToString();
    }

    /// <summary>The part of an area with no hollows that lies within a rectangle.</summary>
    static List<(double X, double Y)> Within(List<(double X, double Y)> area, double left, double bottom, double right, double top)
    {
        foreach (var inside in new Func<(double X, double Y), double>[] { p => p.X - left, p => right - p.X, p => p.Y - bottom, p => top - p.Y })
        {
            var kept = new List<(double X, double Y)>();
            for (var i = 0; i < area.Count; i++)
            {
                var (from, to) = (area[i], area[(i + 1) % area.Count]);
                var (a, b) = (inside(from), inside(to));
                if (a >= 0)
                    kept.Add(from);
                if (a < 0 != b < 0)
                    kept.Add((from.X + (to.X - from.X) * a / (a - b), from.Y + (to.Y - from.Y) * a / (a - b)));
            }
            area = kept;
        }
        return area;
    }

    /// <summary>The shadows of the bars of a chart in space on the plane at the beginning of their axis; bars on one another cast one.</summary>
    string BarCasts(Frame3D frame, IEnumerable<(double X0, double Y0, double Z0, double X1, double Y1, double Z1, string Shape, ChartSeries Series, int Point)> bars)
    {
        var projection = frame.Projection;
        if (!projection.Side.FromAbove)
            return "";
        var plane = frame.ValuePos(frame.Value.Scale.Min);
        var length = Math.Max(frame.W, Math.Max(frame.H, frame.Depth));
        (double X, double Y) At(double along, double z) => frame.Columns ? projection.Map(along, plane, z) : projection.Map(plane, along, z);
        var end = frame.Columns ? frame.W : frame.H;
        var (corner, next, back) = (At(0, 0), At(end, 0), At(0, frame.Depth));
        var scale = Math.Max(Math.Sqrt(Math.Pow(next.X - corner.X, 2) + Math.Pow(next.Y - corner.Y, 2)) / end, Math.Sqrt(Math.Pow(back.X - corner.X, 2) + Math.Pow(back.Y - corner.Y, 2)) / frame.Depth);
        var svg = new StringBuilder();
        static double Place(double value) => Math.Round(value, 6);
        foreach (var alike in bars.Select(b => (Cast: CastOf(b.Series, b.Point), Along: frame.Columns ? (From: Place(b.X0), To: Place(b.X1)) : (From: Place(b.Y0), To: Place(b.Y1)), Deep: (From: Place(b.Z0), To: Place(b.Z1)),
                         Round: b.Shape is "cylinder" or "cone" or "coneToMax"))
                     .Where(b => b.Cast != null).Distinct().GroupBy(b => b.Cast!.Value))
        {
            var (dark, blur) = alike.Key;
            var reach = CastReach * length * blur;
            svg.Append(SoftCast(dark, reach, reach * scale, share => alike.Select(foot =>
            {
                // The same way out from the footprint everywhere: round its corners, too.
                var further = Math.Max(0, reach + CastSoftness * reach * SoftAt(share));
                var (x, z, wide, deep) = ((foot.Along.From + foot.Along.To) / 2, (foot.Deep.From + foot.Deep.To) / 2, (foot.Along.To - foot.Along.From) / 2, (foot.Deep.To - foot.Deep.From) / 2);
                var outline = new List<(double X, double Y)>();
                for (var k = 0; k < (foot.Round ? 36 : 24); k++)
                {
                    var (sin, cos) = Math.SinCos(foot.Round ? k * Math.PI / 18 : (k / 6 * 90 + k % 6 * 18) * Math.PI / 180);
                    var (right, up) = foot.Round ? (cos * (wide + further), sin * (deep + further))
                        : (cos * further + (k / 6 is 0 or 3 ? wide : -wide), sin * further + (k / 6 is 0 or 1 ? deep : -deep));
                    outline.Add((x + right, z + up));
                }
                return Within(outline, 0, 0, end, frame.Depth).Select(p => At(p.X, p.Y)).ToList();
            })));
        }
        return svg.ToString();
    }

    /// <summary>
    /// The shadow under a pie in space: as wide as the pie before it grows, and cut off at a square a little larger; slices that stand apart cast each
    /// their own.
    /// </summary>
    string PieCasts(ChartSeries series, List<(int Index, double Start, double End, double Dx, double Dz)> slices, double floor, Perspective camera)
    {
        var apart = slices.Any(s => Math.Abs(s.Dx) + Math.Abs(s.Dz) > 1e-9);
        var (left, right) = (camera.Map(-1, floor, 0), camera.Map(1, floor, 0));
        var scale = Math.Abs(right.X - left.X) / 2;
        var reachable = 1.058 * (1 + slices.Max(s => Math.Sqrt(s.Dx * s.Dx + s.Dz * s.Dz)));
        var svg = new StringBuilder();
        foreach (var alike in (apart ? slices : slices.Take(1)).Where(s => CastOf(series, s.Index) != null).GroupBy(s => CastOf(series, s.Index)!.Value))
        {
            var (dark, blur) = alike.Key;
            var reach = PieCastReach * 2 * blur;
            svg.Append(SoftCast(dark, reach, reach * scale, share => alike.Select(slice =>
            {
                var further = reach + CastSoftness * reach * SoftAt(share);
                List<(double X, double Y)> outline;
                if (!apart || slice.End - slice.Start > 359.9)
                    outline = [.. Enumerable.Range(0, 60).Select(k => Math.SinCos(k * Math.PI / 30)).Select(a => (slice.Dx + a.Sin * (1 + further), slice.Dz + a.Cos * (1 + further)))];
                else
                {
                    // The slice with a disc drawn along its edge.
                    var steps = Math.Max(1, (int)Math.Ceiling((slice.End - slice.Start) / 6));
                    var edge = Enumerable.Range(0, steps + 1).Select(k => Math.SinCos((slice.Start + (slice.End - slice.Start) * k / steps) * Math.PI / 180)).Select(a => (X: a.Sin, Y: a.Cos)).Append((X: 0, Y: 0));
                    outline = ConvexHull([.. edge.SelectMany(p => Enumerable.Range(0, 24).Select(k => Math.SinCos(k * Math.PI / 12)).Select(a => (slice.Dx + p.X + a.Sin * Math.Max(0, further), slice.Dz + p.Y + a.Cos * Math.Max(0, further))))]);
                }
                return Within(outline, -reachable, -reachable, reachable, reachable).Select(p => camera.Map(p.X, floor, p.Y)).ToList();
            })));
        }
        return svg.ToString();
    }
}
