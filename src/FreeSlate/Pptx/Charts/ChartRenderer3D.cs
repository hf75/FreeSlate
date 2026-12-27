using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Text;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// 3D charts (catalog: chart.threeD). The plot is a box: the category axis along its width, the values along its
/// height and the depth into the screen, with the back wall, the side wall and the floor on its far sides. With
/// right-angle axes (c:rAngAx) the box is drawn in an oblique projection: front faces stay rectangles and the depth
/// runs along (sin rotY, sin rotX) at full length (measured on single boxes with colored walls at 20 rotations).
/// </summary>
public sealed partial class ChartRenderer
{
    /// <summary>The view of c:view3D: rotations, depth and height in percent, right-angle axes, perspective.</summary>
    sealed record View3D(double RotX, double RotY, double DepthPercent, bool RightAngleAxes, double Perspective, double? HeightPercent)
    {
        /// <summary>
        /// A surface seen from straight above without perspective is a contour chart, whatever the element that holds it is called: one with another view
        /// is drawn in space (measured: xlsx/print/c-solidaxes).
        /// </summary>
        public bool Contour => RotX == 90 && Perspective == 0 && !RightAngleAxes;

        /// <summary>
        /// A chart without a view is seen from 15° above and 20° beside, a pie from its front. One whose view leaves angles out is seen
        /// straight on and with right angles, but in the files of Office 2007 as without one (measured in Excel: xlsx/print/c-leftout).
        /// </summary>
        public static View3D Read(ChartModel model, bool pie)
        {
            var view = model.Chart.Element(Ns.C + "view3D");
            var usual = view == null || model.LeftOutIsNo;
            return new View3D(
                ChartModel.Number(view, "rotX") ?? (usual ? 15 : 0),
                ChartModel.Number(view, "rotY") ?? (usual && !pie ? 20 : 0),
                ChartModel.Number(view, "depthPercent") ?? 100,
                view != null && model.Says(view, "rAngAx"),
                ChartModel.Number(view, "perspective") ?? 30,
                ChartModel.Number(view, "hPercent"));
        }
    }

    /// <summary>
    /// How far thick walls (c:thickness) reach past the box: the side wall left or right of it, the floor below or
    /// above it, the back wall behind it.
    /// </summary>
    readonly record struct Slabs(double Left, double Right, double Below, double Above, double Behind);

    /// <summary>How the box of a 3D chart (x right, y up, z away from the viewer; 0…w, 0…h, 0…d) lands on the chart.</summary>
    abstract class Projection3D
    {
        /// <summary>Scales and places the projected box, with its thick walls, in the plot box.</summary>
        public abstract void Fit(double w, double h, double d, Box plot, Slabs slabs = default);

        /// <summary>A point of the box on the chart, in points.</summary>
        public abstract (double X, double Y) Map(double x, double y, double z);

        /// <summary>Whether the face through a point with the given outward normal is turned towards the viewer.</summary>
        public abstract bool Faces((double X, double Y, double Z) point, (double X, double Y, double Z) normal);

        /// <summary>A painting order: things farther from the viewer have larger values.</summary>
        public abstract double Depth(double x, double y, double z);

        /// <summary>Whether things below <paramref name="plane"/> on an axis (0 x, 1 y, 2 z) lie on the viewer's side of it.</summary>
        public abstract bool NearerBelow(int axis, double plane);

        /// <summary>Whether the viewer looks at the box from its right (else from its left) and from above (else from below).</summary>
        public abstract (bool FromRight, bool FromAbove) Side { get; }

        /// <summary>
        /// How far a ball around a point, one unit of the box in radius, reaches on the chart the way
        /// <paramref name="across"/> (a unit vector there) points, in points.
        /// </summary>
        public abstract double Reach((double X, double Y, double Z) point, (double X, double Y) across);

        /// <summary>How many points of a line's width a unit of the box stands for: the scene is as wide as its plot area.</summary>
        public double LineUnit { get; set; } = 1;

        /// <summary>A direction of the box as the camera sees it (x right, y up, z away); right-angle axes keep the box's own.</summary>
        public virtual (double X, double Y, double Z) Seen((double X, double Y, double Z) direction) => direction;

        /// <summary>The direction from a point of the box to the viewer, as the camera sees it; along its axis for right-angle axes.</summary>
        public virtual (double X, double Y, double Z) Towards(double x, double y, double z) => (0, 0, -1);

        /// <summary>The direction to the light of columns, bars, areas, lines and walls, as the box has it (BodyLight).</summary>
        public virtual (double X, double Y, double Z) Lamp => (0.336, 0.481, -0.815);

        /// <summary>The direction from a point of the box to the viewer, as the box has it.</summary>
        public virtual (double X, double Y, double Z) Eyeward(double x, double y, double z) => (0, 0, -1);

        protected static (double X, double Y, double Z) Unit(double x, double y, double z)
        {
            var length = Math.Max(1e-12, Math.Sqrt(x * x + y * y + z * z));
            return (x / length, y / length, z / length);
        }

        /// <summary>The length of a segment of the box on the chart.</summary>
        public double Length((double X, double Y, double Z) a, (double X, double Y, double Z) b)
        {
            var (p, q) = (Map(a.X, a.Y, a.Z), Map(b.X, b.Y, b.Z));
            return Math.Sqrt((p.X - q.X) * (p.X - q.X) + (p.Y - q.Y) * (p.Y - q.Y));
        }
    }

    /// <summary>
    /// The oblique projection of right-angle axes: a point (x, y, z) of the box lies at (x + z sin rotY,
    /// y + z sin rotX), scaled and centered to fit the plot box.
    /// </summary>
    sealed class Oblique(double sx, double sy) : Projection3D
    {
        public double Sx { get; } = sx;
        public double Sy { get; } = sy;
        double scale = 1, offsetX, offsetY;

        public override (double X, double Y) Map(double x, double y, double z) => (offsetX + (x + z * Sx) * scale, offsetY - (y + z * Sy) * scale);

        public override double Reach((double X, double Y, double Z) point, (double X, double Y) across)
        {
            var depth = across.X * Sx - across.Y * Sy;
            return scale * Math.Sqrt(1 + depth * depth);
        }

        public override void Fit(double w, double h, double d, Box plot, Slabs slabs = default)
        {
            // Office keeps a margin around the box and a deeper one behind it. They belong to the box and shrink with it: 1.9 and 4.6 pt
            // where its front is as wide as a plot area of 172 pt, 2.0 and 5.2 pt in one of 618 pt (measured on 36 boxes of bars, columns, lines
            // and areas seen from eight sides, of depths from 0 to 1000 % and with thick walls, on Excel's pages and PowerPoint's
            // slides: the front and the back edges within 0.1 pt: xlsx/print/c-solidaxes).
            var (rim, beyond) = ((1.87 + 0.0003 * plot.W) * w / plot.W, (4.35 + 0.0012 * plot.W) * w / plot.W);
            var deep = d + slabs.Behind + beyond;
            var (u0, u1) = (-slabs.Left - rim + Math.Min(0, deep * Sx), w + slabs.Right + rim + Math.Max(0, deep * Sx));
            var (v0, v1) = (-slabs.Below - rim + Math.Min(0, deep * Sy), h + slabs.Above + rim + Math.Max(0, deep * Sy));
            scale = Math.Min(plot.W / Math.Max(1e-9, u1 - u0), plot.H / Math.Max(1e-9, v1 - v0));
            offsetX = plot.X + (plot.W - (u1 - u0) * scale) / 2 - u0 * scale;
            offsetY = plot.Y + (plot.H - (v1 - v0) * scale) / 2 + v1 * scale;
        }

        // Points along (−sin rotY, −sin rotX, 1) fall on one spot: a face is seen when its normal points against it.
        public override bool Faces((double X, double Y, double Z) point, (double X, double Y, double Z) normal) =>
            -normal.X * Sx - normal.Y * Sy + normal.Z < -1e-9;

        // Far rows first, then along the direction the depth runs, then from the bottom (for boxes in rows).
        public override double Depth(double x, double y, double z) => z * 1e6 - x * Math.Sign(Sx) * 1e3 - y * Math.Sign(Sy);

        // The viewer looks along (−sin rotY, −sin rotX, 1): lower coordinates come first where that direction grows.
        public override bool NearerBelow(int axis, double plane) => axis switch { 0 => -Sx > 0, 1 => -Sy > 0, _ => true };

        public override (bool FromRight, bool FromAbove) Side => (Sx >= 0, Sy >= 0);

        // As far to the side as gives fronts and pyramids their gloss (measured on 21 fronts and 18 pyramids: BodyLight).
        public override (double X, double Y, double Z) Eyeward(double x, double y, double z) => Unit(0.9 * Sx, 0.9 * Sy, -1);
    }

    /// <summary>
    /// The perspective view of charts without right-angle axes. The camera fits the box each way on its own: its
    /// place across is where the box centred across fills the plot area's width, its place up and down where the box
    /// centred that way fills the height, and it backs off to 1.028 times the farther of both distances, so the box is
    /// off centre the way it does not fill (measured on 40 empty column boxes with colored walls, standard and
    /// clustered, rotations 10–80°, elevations 5–45°, perspectives 20–100, depths 40–400 % and seven plot areas: the
    /// corners within 1–5 px, where centring both ways was up to 77 px off; the distance on the labels of 20 charts on Excel's
    /// pages and PowerPoint's slides, within 0.1 pt of 420: xlsx/print/c-solidaxes; without perspective on Word's documents
    /// docx/local/sfb-160, sfb-165 and sfb-n137).
    /// </summary>
    sealed class PerspectiveBox(View3D view) : Projection3D
    {
        const double BackOff = 1.028;
        readonly Perspective camera = new(view.RotX, view.RotY);
        double cx, cy, cz;

        public override void Fit(double w, double h, double d, Box plot, Slabs slabs = default)
        {
            var (x0, x1, y0, y1, z1) = (-slabs.Left, w + slabs.Right, -slabs.Below, h + slabs.Above, d + slabs.Behind);
            (cx, cy, cz) = ((x0 + x1) / 2, (y0 + y1) / 2, z1 / 2);
            var (hx, hy, hz) = ((x1 - x0) / 2, (y1 - y0) / 2, z1 / 2);
            var volume = new List<(double X, double Y, double Z)>();
            foreach (var x in new[] { -hx, hx })
                foreach (var y in new[] { -hy, hy })
                    foreach (var z in new[] { -hz, hz })
                        volume.Add(camera.View(x, y, z));
            camera.Fit(volume, plot, view.Perspective / 2, eachWay: true, BackOff);
        }

        public override (double X, double Y) Map(double x, double y, double z) => camera.Map(x - cx, y - cy, z - cz);

        public override double Reach((double X, double Y, double Z) point, (double X, double Y) across) =>
            camera.ScaleAt(camera.View(point.X - cx, point.Y - cy, point.Z - cz));

        public override bool Faces((double X, double Y, double Z) point, (double X, double Y, double Z) normal)
        {
            var p = camera.View(point.X - cx, point.Y - cy, point.Z - cz);
            var n = camera.View(normal.X, normal.Y, normal.Z);
            var eye = camera.Eye;
            return (eye.X - p.X) * n.X + (eye.Y - p.Y) * n.Y + (eye.Z - p.Z) * n.Z > 1e-9;
        }

        public override double Depth(double x, double y, double z) => camera.View(x - cx, y - cy, z - cz).Z;

        public override (double X, double Y, double Z) Seen((double X, double Y, double Z) direction) => camera.View(direction.X, direction.Y, direction.Z);

        public override (double X, double Y, double Z) Towards(double x, double y, double z)
        {
            var (p, eye) = (camera.View(x - cx, y - cy, z - cz), camera.Eye);
            return Unit(eye.X - p.X, eye.Y - p.Y, eye.Z - p.Z);
        }

        // The light stands on the viewer's side of the box.
        public override (double X, double Y, double Z) Lamp =>
            (Side.FromRight ? base.Lamp.X : -base.Lamp.X, base.Lamp.Y, NearerBelow(2, cz) ? base.Lamp.Z : -base.Lamp.Z);

        public override (double X, double Y, double Z) Eyeward(double x, double y, double z)
        {
            var eye = camera.ToModel(camera.Eye);
            return Unit(eye.X + cx - x, eye.Y + cy - y, eye.Z + cz - z);
        }

        public override bool NearerBelow(int axis, double plane)
        {
            var eye = camera.ToModel(camera.Eye);
            return (axis switch { 0 => eye.X + cx, 1 => eye.Y + cy, _ => eye.Z + cz }) < plane;
        }

        public override (bool FromRight, bool FromAbove) Side
        {
            get
            {
                // An eye right in front counts as from the right (measured: at rotY 0 the side wall stands on the left).
                var eye = camera.ToModel(camera.Eye);
                return (eye.X > -1e-9, eye.Y > -1e-9);
            }
        }
    }

    /// <summary>The 3D chart of the plot area, or null when it is not one this renderer draws in 3D.</summary>
    string? Chart3D(List<ChartGroup> groups, Box outer)
    {
        var group = groups.FirstOrDefault(g => g.IsSurface || g.Type.EndsWith("3DChart", StringComparison.Ordinal));
        if (group == null)
            return null;
        var view = View3D.Read(model, group.IsPie);
        if (group.IsBar || group.IsArea || group.IsLine || group.IsSurface)
            return Axes3D(group, outer, view, ManualOuterPlot());
        if (group.Type == "pie3DChart")
            return Pie3D(group, PlotBox(outer, square: false), view);
        return null;
    }

    /// <summary>
    /// The light of a 3D surface's walls, and in Word of its facets: 0.4 + 0.75 n · (0.572, 0.586, −0.574) for the unit
    /// normal n of the side the viewer sees, as the camera sees it (with right-angle axes as it lies in the box).
    /// </summary>
    static double SurfaceLight((double X, double Y, double Z) n) => 0.4 + 0.75 * Math.Max(0, n.X * 0.572 + n.Y * 0.586 - n.Z * 0.574);

    /// <summary>
    /// The white a surface adds to its color where it throws the light to the viewer: 0.22 times the 28th power of the
    /// cosine between its normal and the direction halfway between the light, (1, 1, −1) / √3, and the viewer (measured
    /// in Excel on 4,503 pieces of surfaces: half of them within 0.7 of 255, 19 of 20 within 2.3).
    /// </summary>
    static double SurfaceGloss((double X, double Y, double Z) n, (double X, double Y, double Z) viewer)
    {
        const double Light = 0.57735;
        var half = (X: viewer.X + Light, Y: viewer.Y + Light, Z: viewer.Z - Light);
        var length = Math.Sqrt(half.X * half.X + half.Y * half.Y + half.Z * half.Z);
        var cosine = length < 1e-9 || n.X + n.Y - n.Z <= 0 ? 0 : (n.X * half.X + n.Y * half.Y + n.Z * half.Z) / length;
        return cosine <= 0 ? 0 : 0.22 * Math.Pow(cosine, 28);
    }

    /// <summary>The frame of a 3D chart with axes: the box in its projection, the value scale and the data positions.</summary>
    sealed class Frame3D
    {
        public required Projection3D Projection { get; init; }
        public required bool Columns { get; init; }
        public required int Categories { get; init; }
        public required double CategoryWidth { get; init; }
        public required double RowDepth { get; init; }
        public required double Depth { get; init; }
        public required AxisLayout Value { get; init; }
        public required ChartAxis CategoryAxis { get; init; }
        public required bool Between { get; init; }
        public int SeriesCount { get; init; } = 1;

        /// <summary>Every series has a row of its own.</summary>
        public bool Rows { get; init; }

        /// <summary>Series stand on their ticks (surfaces) rather than in the middle of their rows.</summary>
        public bool SeriesOnTicks { get; init; }

        /// <summary>The first series stands at the back.</summary>
        public bool SeriesReversed { get; init; }

        public double W { get; set; } = 1;
        public double H { get; set; } = 1;

        /// <summary>A value's position along the value side of the box (height of columns, width of bars).</summary>
        public double ValuePos(double v)
        {
            var at = Value.Scale.Fraction(Math.Clamp(v, Value.Scale.Min, Value.Scale.Max));
            return (Value.Axis.Reversed ? 1 - at : at) * (Columns ? H : W);
        }

        /// <summary>A position along the category side (0 … 1 of it).</summary>
        public double CategoryPos(double t) => (CategoryAxis.Reversed ? 1 - t : t) * (Columns ? W : H);

        /// <summary>Where category i's data point sits: in its middle, or on its tick (areas).</summary>
        public double CategoryCenter(int i) =>
            CategoryPos(Between ? (i + 0.5) * CategoryWidth : Categories > 1 ? i / (double)(Categories - 1) : 0.5);

        /// <summary>The depth of series k's data.</summary>
        public double SeriesPos(int k) => SeriesOnTicks ? SeriesCount > 1 ? SeriesMark(k) : Depth / 2 : SeriesMark(k + 0.5);

        /// <summary>The depth so many series from the first on.</summary>
        public double SeriesMark(double place)
        {
            var at = SeriesOnTicks ? place / Math.Max(1, SeriesCount - 1) * Depth : place * RowDepth;
            return SeriesReversed ? Depth - at : at;
        }

        /// <summary>The middle of a series' bodies in the depth.</summary>
        public double RowCenter(int k) => Rows ? SeriesPos(k) : Depth / 2;

        public double SideX => Projection.Side.FromRight ? 0 : W;
        public double FloorY => Projection.Side.FromAbove ? 0 : H;
    }

    /// <summary>The bars of a 3D bar chart, from the back, then in the direction the depth runs, then from the bottom.</summary>
    string BarSeries3D(ChartGroup group, Frame3D frame, double gap, double gapDepth, double barWidth)
    {
        var series = group.Series;
        var (projection, c) = (frame.Projection, frame.CategoryWidth);
        (double X, double Y, double Z) Point(double along, double across, double z) => frame.Columns ? (along, across, z) : (across, along, z);
        var cross = CrossValue(frame.Value, frame.CategoryAxis);
        var groupShape = ChartModel.Val(group.Element, "shape") ?? "box";
        var bars = new List<(double X0, double Y0, double Z0, double X1, double Y1, double Z1, Fill Fill, Outline? Outline, string Shape, double Base, double Apex,
            ChartSeries Series, int Point, double From, double To, double Reached)>();
        for (var i = 0; i < frame.Categories; i++)
        {
            double positive = 0, negative = 0;
            var total = group.PercentStacked ? series.Sum(s => Math.Abs(s.Values.ElementAtOrDefault(i) ?? 0)) : 1;
            // A stack of cones or pyramids tapers over the whole stack.
            var stackTop = group.Stacked ? series.Sum(s => Math.Max(0, s.Values.ElementAtOrDefault(i) ?? 0)) / (group.PercentStacked && total != 0 ? total : 1) : 0;
            for (var k = 0; k < series.Count; k++)
            {
                if (series[k].Values.ElementAtOrDefault(i) is not { } v)
                    continue;
                double from, to;
                if (group.Stacked)
                {
                    if (group.PercentStacked) v = total == 0 ? 0 : v / total;
                    if (v >= 0) { from = positive; positive += v; to = positive; }
                    else { from = negative; negative += v; to = negative; }
                }
                else
                {
                    (from, to) = (cross, v);
                }
                var slot = group.Stacked || frame.Rows ? 0 : k;
                var a0 = frame.CategoryPos(i * c + gap * barWidth / 2 + slot * barWidth);
                var a1 = frame.CategoryPos(i * c + gap * barWidth / 2 + (slot + 1) * barWidth);
                var (zCenter, half) = (frame.RowCenter(k), frame.RowDepth / (1 + gapDepth) / 2);
                var (v0, v1) = (frame.ValuePos(from), frame.ValuePos(to));
                var (p0, p1) = (Point(Math.Min(a0, a1), Math.Min(v0, v1), zCenter - half), Point(Math.Max(a0, a1), Math.Max(v0, v1), zCenter + half));
                var shape = ChartModel.Val(series[k].Element, "shape") ?? groupShape;
                // Cones and pyramids end in a point: at the bar's end, the stack's end or the axis maximum (…ToMax).
                var (solidBase, apex) = shape switch
                {
                    "coneToMax" or "pyramidToMax" => (frame.ValuePos(cross), frame.ValuePos(frame.Value.Scale.Max)),
                    _ when group.Stacked => (frame.ValuePos(0), frame.ValuePos(stackTop)),
                    _ => (frame.ValuePos(from), frame.ValuePos(to)),
                };
                var (fill, outline) = series[k].Values[i] < 0 && Inverted(series[k], i) is { } inverted ? inverted : (PointFill(group, series[k], i), PointOutline(series[k], i));
                bars.Add((p0.X, p0.Y, p0.Z, p1.X, p1.Y, p1.Z, fill, outline, shape, solidBase, apex, series[k], i, v0, v1, to));
            }
        }
        var ordered = projection is Oblique oblique
            ? bars.OrderByDescending(b => b.Z0).ThenBy(b => oblique.Sx >= 0 ? b.X0 : -b.X1).ThenBy(b => oblique.Sy >= 0 ? b.Y0 : -b.Y1).ToList()
            : BackToFront(bars, b => (b.X0, b.Y0, b.Z0, b.X1, b.Y1, b.Z1), projection);
        var svg = new StringBuilder(BarCasts(frame, bars.Select(b => (b.X0, b.Y0, b.Z0, b.X1, b.Y1, b.Z1, b.Shape, b.Series, b.Point))));
        foreach (var bar in ordered)
        {
            svg.Append(Part(bar.Series, bar.Point, bar.Shape switch
            {
                "cylinder" or "cone" or "coneToMax" or "pyramid" or "pyramidToMax" =>
                    Solid3D(projection, bar.X0, bar.Y0, bar.Z0, bar.X1, bar.Y1, bar.Z1, bar.Fill, bar.Outline, bar.Shape, frame.Columns, bar.Base, bar.Apex),
                _ => Box3D(projection, bar.X0, bar.Y0, bar.Z0, bar.X1, bar.Y1, bar.Z1, bar.Fill, bar.Outline),
            }));
            if (Marked)
                svg.Append(BodySpot(bar.Series, bar.Point, new[] { bar.X0, bar.X1 }.SelectMany(x => new[] { bar.Y0, bar.Y1 }.SelectMany(y => new[] { bar.Z0, bar.Z1 }.Select(z => projection.Map(x, y, z)))).Select(p => (p.X, p.Y))));
        }

        // Data labels: 3 pt beyond the front edge of the bar's end (outEnd, the default; measured in Excel with letters of 5
        // to 20 pt at 24 turns), or on the front face (ctr, the default of stacked bars; inEnd, inBase).
        foreach (var bar in bars)
        {
            if (DataLabel(group, bar.Series, bar.Point) is not { } spec || bar.Series.Values.ElementAtOrDefault(bar.Point) is not { } raw || Beyond(frame.Value, bar.Reached))
                continue;
            var label = LabelText(spec, bar.Series, bar.Point, raw, bar.Series.Values.Sum(v => Math.Abs(v ?? 0)));
            var (w, h) = LabelSize(spec, label);
            var position = spec.Position ?? (group.Stacked ? "ctr" : "outEnd");
            var (x0, x1, y0, y1, z0, z1) = (bar.X0, bar.X1, bar.Y0, bar.Y1, bar.Z0, bar.Z1);
            var front = Math.Min(z0, z1);
            // The front face's middle across the bar.
            var end = bar.To;
            var startPoint = frame.Columns ? projection.Map((x0 + x1) / 2, bar.From, front) : projection.Map(bar.From, (y0 + y1) / 2, front);
            var endPoint = frame.Columns ? projection.Map((x0 + x1) / 2, end, front) : projection.Map(end, (y0 + y1) / 2, front);
            // Which way the bar grows on the chart: up or down for columns, right or left for bars.
            var grows = frame.Columns ? Math.Sign(startPoint.Y - endPoint.Y) : Math.Sign(endPoint.X - startPoint.X);
            if (grows == 0)
                grows = 1;
            Box box;
            if (frame.Columns)
            {
                var cx = endPoint.X;
                var y = position switch
                {
                    "ctr" => (startPoint.Y + endPoint.Y) / 2 - h / 2,
                    "inEnd" => grows > 0 ? endPoint.Y + LabelOffset : endPoint.Y - LabelOffset - h,
                    "inBase" => grows > 0 ? startPoint.Y - LabelOffset - h : startPoint.Y + LabelOffset,
                    _ => grows > 0 ? endPoint.Y - LabelOffset - h : endPoint.Y + LabelOffset,
                };
                box = new Box(cx - w / 2, y, w, h);
            }
            else
            {
                var cy = endPoint.Y;
                var x = position switch
                {
                    "ctr" => (startPoint.X + endPoint.X) / 2 - w / 2,
                    "inEnd" => grows > 0 ? endPoint.X - LabelOffset - w : endPoint.X + LabelOffset,
                    "inBase" => grows > 0 ? startPoint.X + LabelOffset : startPoint.X - LabelOffset - w,
                    _ => grows > 0 ? endPoint.X + LabelOffset : endPoint.X - LabelOffset - w,
                };
                box = new Box(x, cy - h / 2, w, h);
            }
            var placed = Moved(spec, box);
            var start = dataLabels.Length;
            // The line to a moved label begins at the front of the bar.
            var (low, high) = (Math.Min(bar.From, bar.To), Math.Max(bar.From, bar.To));
            List<(double X, double Y)> corners = frame.Columns
                ? [projection.Map(x0, low, front), projection.Map(x1, low, front), projection.Map(x1, high, front), projection.Map(x0, high, front)]
                : [projection.Map(low, y0, front), projection.Map(high, y0, front), projection.Map(high, y1, front), projection.Map(low, y1, front)];
            List<(double X, double Y)> middles = [.. corners.Select((c, i) => corners[(i + 1) % 4] is var next ? ((c.X + next.X) / 2, (c.Y + next.Y) / 2) : c)];
            LeaderTo(spec, placed, middles, corners);
            var (one, other) = frame.Columns ? (middles[3], middles[1]) : (middles[0], middles[2]);
            DrawLabel(spec, label, placed.X, placed.Y, start, BarTip(group.Stacked, placed, startPoint, endPoint, (frame.Columns ? one.X <= other.X : one.Y <= other.Y) ? (one, other) : (other, one)));
        }
        return svg.ToString();
    }

    /// <summary>
    /// Boxes from the back to the front: a box comes before every box whose picture overlaps its own and which a plane
    /// between the two puts on the viewer's side; others keep the order of their centers' depth (in perspective a tall
    /// bar's center can lie nearer than a short bar's in front of it).
    /// </summary>
    static List<T> BackToFront<T>(List<T> items, Func<T, (double X0, double Y0, double Z0, double X1, double Y1, double Z1)> boxOf, Projection3D projection)
    {
        var n = items.Count;
        var boxes = items.Select(boxOf).ToList();
        var depth = boxes.Select(b => projection.Depth((b.X0 + b.X1) / 2, (b.Y0 + b.Y1) / 2, (b.Z0 + b.Z1) / 2)).ToList();
        var bounds = boxes.Select(b =>
        {
            var corners = new[] { b.X0, b.X1 }.SelectMany(x => new[] { b.Y0, b.Y1 }.SelectMany(y => new[] { b.Z0, b.Z1 }.Select(z => projection.Map(x, y, z)))).ToList();
            return (L: corners.Min(c => c.X), T: corners.Min(c => c.Y), R: corners.Max(c => c.X), B: corners.Max(c => c.Y));
        }).ToList();
        var later = Enumerable.Range(0, n).Select(_ => new List<int>()).ToArray();
        var before = new int[n];
        static (double Lo, double Hi) Range((double X0, double Y0, double Z0, double X1, double Y1, double Z1) b, int axis) => axis switch
        {
            0 => (Math.Min(b.X0, b.X1), Math.Max(b.X0, b.X1)),
            1 => (Math.Min(b.Y0, b.Y1), Math.Max(b.Y0, b.Y1)),
            _ => (Math.Min(b.Z0, b.Z1), Math.Max(b.Z0, b.Z1)),
        };
        for (var i = 0; i < n; i++)
        {
            for (var j = i + 1; j < n; j++)
            {
                if (bounds[i].R <= bounds[j].L || bounds[j].R <= bounds[i].L || bounds[i].B <= bounds[j].T || bounds[j].B <= bounds[i].T)
                    continue;
                for (var axis = 0; axis < 3; axis++)
                {
                    var (a, b) = (Range(boxes[i], axis), Range(boxes[j], axis));
                    var eps = 1e-9 * Math.Max(1, Math.Abs(a.Hi) + Math.Abs(b.Hi));
                    int low, high;
                    double plane;
                    if (a.Hi <= b.Lo + eps) (low, high, plane) = (i, j, (a.Hi + b.Lo) / 2);
                    else if (b.Hi <= a.Lo + eps) (low, high, plane) = (j, i, (b.Hi + a.Lo) / 2);
                    else continue;
                    // The one on the viewer's side of the plane is painted last.
                    var (back, front) = projection.NearerBelow(axis, plane) ? (high, low) : (low, high);
                    later[back].Add(front);
                    before[front]++;
                    break;
                }
            }
        }
        var order = new List<T>(n);
        var done = new bool[n];
        var ready = new SortedSet<(double Depth, int Index)>(Enumerable.Range(0, n).Where(i => before[i] == 0).Select(i => (-depth[i], i)));
        while (order.Count < n)
        {
            int next;
            if (ready.Count > 0)
            {
                next = ready.Min.Index;
                ready.Remove(ready.Min);
            }
            else
            {
                // A cycle (boxes that cross): the farthest one left goes first.
                next = Enumerable.Range(0, n).Where(i => !done[i]).OrderByDescending(i => depth[i]).First();
            }
            if (done[next])
                continue;
            done[next] = true;
            order.Add(items[next]);
            foreach (var k in later[next])
            {
                if (!done[k] && --before[k] == 0)
                    ready.Add((-depth[k], k));
            }
        }
        return order;
    }

    /// <summary>
    /// The areas of a 3D area chart: every series a slab in its row (stacked areas share one), its front face the
    /// area, its top and ends lit by the chart light for their slope; rows from the back.
    /// </summary>
    string AreaSeries3D(ChartGroup group, Frame3D frame, double gapDepth)
    {
        var projection = frame.Projection;
        var series = group.Series;
        var svg = new StringBuilder();
        var stack = new double[frame.Categories];
        var slabs = new List<(int Index, double Z0, double Z1, List<(double X, double Y0, double Y1)> Points)>();
        for (var k = 0; k < series.Count; k++)
        {
            var total = new double[frame.Categories];
            var points = new List<(double X, double Y0, double Y1)>();
            for (var i = 0; i < frame.Categories; i++)
            {
                var v = series[k].Values.ElementAtOrDefault(i) ?? 0;
                if (group.PercentStacked)
                {
                    var sum = series.Sum(s => Math.Abs(s.Values.ElementAtOrDefault(i) ?? 0));
                    v = sum == 0 ? 0 : v / sum;
                }
                var from = group.Stacked ? stack[i] : 0;
                var to = from + v;
                if (group.Stacked) stack[i] = to;
                var (y0, y1) = (frame.ValuePos(from), frame.ValuePos(to));
                points.Add((frame.CategoryCenter(i), Math.Min(y0, y1), Math.Max(y0, y1)));
                svg.Append(FlatSpot(series[k], i, frame, frame.CategoryCenter(i), y1, y0));
            }
            var (zCenter, half) = (frame.RowCenter(k), frame.RowDepth / (1 + gapDepth) / 2);
            slabs.Add((k, zCenter - half, zCenter + half, points));
        }
        foreach (var slab in slabs.OrderByDescending(s => projection.Depth(frame.W / 2, frame.H / 2, (s.Z0 + s.Z1) / 2)))
        {
            var partStart = svg.Length;
            var fill = PointFill(group, series[slab.Index], -1);
            var outline = SeriesOutline(group, series[slab.Index]);
            var pts = slab.Points;
            var (z0, z1) = (slab.Z0, slab.Z1);
            if (pts.Count == 0)
                continue;
            // Back face, ends and tops where they face the viewer, then the front face.
            var shown = new List<LitFace>();
            var (low, high, left, right) = (pts.Min(p => p.Y0), pts.Max(p => p.Y1), pts.Min(p => p.X), pts.Max(p => p.X));
            var skin = Skin.Front(fill, left, low, right, high);
            LitFace Lit(IReadOnlyList<(double X, double Y, double Z)> corners, (double X, double Y, double Z) normal) =>
                new(corners, BodyLight(projection, (corners.Average(p => p.X), corners.Average(p => p.Y), corners.Average(p => p.Z)), normal), skin);
            if (projection.Faces((pts[0].X, pts[0].Y1, z1), (0, 0, 1)))
                shown.Add(Lit([.. pts.Select(p => (p.X, p.Y1, z1)), .. pts.AsEnumerable().Reverse().Select(p => (p.X, p.Y0, z1))], (0, 0, 1)));
            var faces = new List<(double Depth, LitFace Face)>();
            for (var i = 0; i + 1 < pts.Count; i++)
            {
                var (a, b) = (pts[i], pts[i + 1]);
                // The top of the segment: its outward normal is perpendicular to it, pointing up.
                var (nx, ny) = (-(b.Y1 - a.Y1), b.X - a.X);
                if (ny < 0) (nx, ny) = (-nx, -ny);
                (double X, double Y, double Z)[] top = [(a.X, a.Y1, z0), (b.X, b.Y1, z0), (b.X, b.Y1, z1), (a.X, a.Y1, z1)];
                if (projection.Faces(((a.X + b.X) / 2, (a.Y1 + b.Y1) / 2, (z0 + z1) / 2), (nx, ny, 0)))
                    faces.Add((projection.Depth((a.X + b.X) / 2, (a.Y1 + b.Y1) / 2, (z0 + z1) / 2), Lit(top, (nx, ny, 0))));
            }
            foreach (var (end, n) in new[] { (pts[0], -1.0), (pts[^1], 1.0) })
            {
                if (projection.Faces((end.X, (end.Y0 + end.Y1) / 2, (z0 + z1) / 2), (n, 0, 0)))
                    faces.Add((projection.Depth(end.X, (end.Y0 + end.Y1) / 2, (z0 + z1) / 2),
                        Lit([(end.X, end.Y0, z0), (end.X, end.Y1, z0), (end.X, end.Y1, z1), (end.X, end.Y0, z1)], (n, 0, 0))));
            }
            shown.AddRange(faces.OrderByDescending(f => f.Depth).Select(f => f.Face));
            if (projection.Faces((pts[0].X, pts[0].Y1, z0), (0, 0, -1)))
                shown.Add(Lit([.. pts.Select(p => (p.X, p.Y1, z0)), .. pts.AsEnumerable().Reverse().Select(p => (p.X, p.Y0, z0))], (0, 0, -1)));
            svg.Append(Body(projection, shown, outline));
            WrapPart(svg, partStart, series[slab.Index], -1);
        }

        // Data labels in the middle of their band, halfway into the slab (measured: a 3D area's values halfway up at their
        // categories).
        foreach (var slab in slabs)
        {
            var s = series[slab.Index];
            for (var i = 0; i < slab.Points.Count; i++)
            {
                if (DataLabel(group, s, i) is not { } spec || s.Values.ElementAtOrDefault(i) is not { } raw)
                    continue;
                var label = LabelText(spec, s, i, raw, s.Values.Sum(v => Math.Abs(v ?? 0)));
                var p = slab.Points[i];
                var (x, y) = projection.Map(p.X, (p.Y0 + p.Y1) / 2, (slab.Z0 + slab.Z1) / 2);
                LabelAtPoint(spec, label, x, y, "ctr", point: projection.Map(p.X, (p.Y0 + p.Y1) / 2, Math.Min(slab.Z0, slab.Z1)));
            }
        }
        return svg.ToString();
    }

    /// <summary>
    /// The lines of a 3D line chart: every series a ribbon in its row, a thin slab along the line whose top and
    /// front are lit by the chart light for their slope; rows from the back.
    /// </summary>
    string LineSeries3D(ChartGroup group, Frame3D frame, double gapDepth)
    {
        var projection = frame.Projection;
        var series = group.Series;
        var svg = new StringBuilder();
        // The ribbon is as thick as a twentieth of its depth, at least 1 pt on the chart (measured roughly).
        foreach (var k in Enumerable.Range(0, series.Count).OrderByDescending(k => projection.Depth(frame.W / 2, frame.H / 2, frame.RowCenter(k))))
        {
            var outline = SeriesOutline(group, series[k]);
            var (zCenter, half) = (frame.RowCenter(k), frame.RowDepth / (1 + gapDepth) / 2);
            var (z0, z1) = (zCenter - half, zCenter + half);
            var thickness = half * 2 / 20;
            var points = new List<(double X, double Y)?>();
            for (var i = 0; i < frame.Categories; i++)
            {
                points.Add(series[k].Values.ElementAtOrDefault(i) is { } v ? (frame.CategoryCenter(i), frame.ValuePos(v)) : null);
                if (points[i] is { } at)
                    svg.Append(FlatSpot(series[k], i, frame, at.X, at.Y));
            }
            var faces = new List<(double Depth, LitFace Face, int Point)>();
            for (var i = 0; i + 1 < points.Count; i++)
            {
                if (points[i] is not { } a || points[i + 1] is not { } b)
                    continue;
                var (nx, ny) = (-(b.Y - a.Y), b.X - a.X);
                if (ny < 0) (nx, ny) = (-nx, -ny);
                var length = Math.Sqrt(nx * nx + ny * ny);
                var (ox, oy) = (nx / length * thickness / 2, ny / length * thickness / 2);
                (double X, double Y, double Z)[] top = [(a.X + ox, a.Y + oy, z0), (b.X + ox, b.Y + oy, z0), (b.X + ox, b.Y + oy, z1), (a.X + ox, a.Y + oy, z1)];
                (double X, double Y, double Z)[] under = [(a.X - ox, a.Y - oy, z0), (b.X - ox, b.Y - oy, z0), (b.X - ox, b.Y - oy, z1), (a.X - ox, a.Y - oy, z1)];
                (double X, double Y, double Z)[] front = [(a.X + ox, a.Y + oy, z0), (b.X + ox, b.Y + oy, z0), (b.X - ox, b.Y - oy, z0), (a.X - ox, a.Y - oy, z0)];
                var centre = ((a.X + b.X) / 2, (a.Y + b.Y) / 2, (z0 + z1) / 2);
                var depthOf = projection.Depth(centre.Item1, centre.Item2, centre.Item3);
                // Each piece from point to point has the whole fill, that of the point it leads to where the colors vary.
                var skin = Skin.Front(PointFill(group, series[k], Varied(group) ? i + 1 : -1), a.X, a.Y, b.X, b.Y);
                if (projection.Faces(centre, (nx, ny, 0)))
                    faces.Add((depthOf, new LitFace(top, BodyLight(projection, centre, (nx, ny, 0)), skin), i + 1));
                else
                    faces.Add((depthOf, new LitFace(under, BodyLight(projection, centre, (-nx, -ny, 0)), skin), i + 1));
                faces.Add((depthOf - 1e-6, new LitFace(front, BodyLight(projection, centre, (0, 0, -1)), skin), i + 1));
            }
            var ordered = faces.OrderByDescending(f => f.Depth).ToList();
            var ribbon = series[k];
            svg.Append(Body(projection, [.. ordered.Select(f => f.Face)], outline, (i, face) => Part(ribbon, ordered[i].Point, face)));
        }

        // Data labels beside their points halfway into the ribbon, right of them like on flat lines.
        for (var k = 0; k < series.Count; k++)
        {
            for (var i = 0; i < frame.Categories; i++)
            {
                if (DataLabel(group, series[k], i) is not { } spec || series[k].Values.ElementAtOrDefault(i) is not { } raw)
                    continue;
                var label = LabelText(spec, series[k], i, raw, series[k].Values.Sum(v => Math.Abs(v ?? 0)));
                var (x, y) = projection.Map(frame.CategoryCenter(i), frame.ValuePos(raw), frame.RowCenter(k));
                LabelAtPoint(spec, label, x, y, spec.Position switch { "l" or "t" or "b" or "ctr" => spec.Position, _ => "r" },
                    point: projection.Map(frame.CategoryCenter(i), frame.ValuePos(raw), frame.RowCenter(k) - frame.RowDepth / (1 + gapDepth) / 2));
            }
        }
        return svg.ToString();
    }

    /// <summary>
    /// The surface of a 3D surface chart: the grid of categories (left to right, on their ticks) and series (front to
    /// back, on theirs) at the values' heights, cut into triangles along each cell's diagonal with the larger sum
    /// (measured on folded cells) and every triangle into the value axis' bands, each piece in its band's fill lit for
    /// the triangle's slope; a wireframe draws the grid lines in the bands' lines instead.
    /// </summary>
    string SurfaceSeries3D(ChartGroup group, Frame3D frame, bool contour)
    {
        var projection = frame.Projection;
        var series = group.Series;
        var (nCat, nSer) = (frame.Categories, series.Count);
        // The bands of the legend (the value axis' steps).
        var bands = Bands(SurfaceScale(group));
        if (bands.Count == 0 || nSer == 0)
            return "";
        var fills = Enumerable.Range(0, bands.Count).Select(b => BandFill(group, b, bands.Count)).ToList();
        var lines = Enumerable.Range(0, bands.Count).Select(b => BandLine(group, b, bands.Count)).ToList();
        var wireframe = Wired(group);
        double X(int i) => frame.CategoryCenter(i);
        double Z(int k) => frame.SeriesPos(k);
        double Value(int k, int i) => series[k].Values.ElementAtOrDefault(i) ?? 0;
        double Height(double v) => frame.ValuePos(v);

        // The light of 3D surfaces (measured on single cells of known slope in 39 views): in perspective it stays with
        // the camera, 0.821 + 0.313 n · (0.768, 0.182, −0.614) for the normal as the camera sees it (x right, y up,
        // z away); with right-angle axes it stays with the box, 0.641 + 0.380 n · (0.616, 0.491, −0.616) at any
        // rotation.
        var (ambient, strength, light) = projection is PerspectiveBox
            ? (0.821, 0.313, (X: 0.768, Y: 0.182, Z: -0.614))
            : (0.641, 0.380, (X: 0.616, Y: 0.491, Z: -0.616));
        // Word, whose PDFs carry the plot as a picture of about 200 dpi, lights the facets as the walls (SurfaceLight)
        // for the side the viewer sees, so facets seen from below get 0.4, and lays a linear gradient fill on the
        // floor as on a shape, its top at the last series: each facet is the gradient at its place times one factor
        // (measured on the pictures of libreoffice/extras-ooxmlexport/tdf128207, seen from behind without perspective,
        // a gradient at 270°: the factor within 1 % across each facet and fitted by 0.4 + 0.746 n · (0.580, 0.574,
        // −0.577) on eight facets within 0.007, a facet from below 0.397, where the gradient laid the other way or
        // along the categories leaves 4 to 21 % across a facet; powertools/CU015, gradients at 90° in perspective, and
        // generated/charts-more2, solid fills: the walls' light within 0.02, facets from below 0.397 to 0.400). Only
        // views without right-angle axes are measured.
        var word = slide.Presentation.Word || contour;

        // A height field is drawn back to front by its grid cells on the floor (steep facets would sort wrongly by
        // their own centres), each cell's two triangles by theirs.
        var triangles = new List<(double Cell, double Depth, (double X, double Z, double V)[] Corners, double Top)>();
        var net = new SurfaceLines(bands, []);
        for (var k = 0; k + 1 < nSer; k++)
        {
            for (var i = 0; i + 1 < nCat; i++)
            {
                var a = (X(i), Z(k), Value(k, i));
                var b = (X(i + 1), Z(k), Value(k, i + 1));
                var c = (X(i), Z(k + 1), Value(k + 1, i));
                var e = (X(i + 1), Z(k + 1), Value(k + 1, i + 1));
                (double X, double Z, double V)[][] pair = a.Item3 + e.Item3 >= c.Item3 + b.Item3 ? [[a, b, e], [a, e, c]] : [[c, a, b], [c, b, e]];
                var cell = projection.Depth((X(i) + X(i + 1)) / 2, frame.FloorY, (Z(k) + Z(k + 1)) / 2);
                var top = wireframe ? net.TopContour(a.Item3, b.Item3, c.Item3, e.Item3) : double.NaN;
                foreach (var t in pair)
                    triangles.Add((cell, projection.Depth(t.Average(p => p.X), Height(t.Average(p => p.V)), t.Average(p => p.Z)), t, top));
            }
        }

        var svg = new StringBuilder();
        var lined = lines.Any(line => line != null);
        if (lined)
            net = new SurfaceLines(bands, triangles.Select(t => t.Corners.Select(p => (p.X, p.Z, p.V)).ToArray()));
        void Draw(IEnumerable<(int Band, (double X, double Y, double V) From, (double X, double Y, double V) To)> pieces)
        {
            foreach (var (band, from, to) in pieces)
                if (lines[band] is { } line)
                    svg.Append($"<path d=\"M{XY(projection.Map(from.X, Height(from.V), from.Y))}L{XY(projection.Map(to.X, Height(to.V), to.Y))}\" fill=\"none\"{paint.Stroke(line, 0, 0, defs)}/>");
        }
        if (wireframe)
        {
            // Grid lines along the categories and along the series, then the contours where the surface crosses a band
            // boundary.
            for (var k = 0; k < nSer; k++)
                for (var i = 0; i + 1 < nCat; i++)
                    Draw(net.Edge((X(i), Z(k), Value(k, i)), (X(i + 1), Z(k), Value(k, i + 1))));
            for (var i = 0; i < nCat; i++)
                for (var k = 0; k + 1 < nSer; k++)
                    Draw(net.Edge((X(i), Z(k), Value(k, i)), (X(i), Z(k + 1), Value(k + 1, i))));
            foreach (var (_, _, corners, top) in triangles)
                Draw(net.Contours(corners, top));
            return svg.ToString();
        }

        foreach (var (_, _, corners, _) in triangles.OrderByDescending(t => t.Cell).ThenByDescending(t => t.Depth))
        {
            // The facet's normal in the box (y up): its value gradient over the floor.
            var p3 = corners.Select(p => (p.X, Y: Height(p.V), p.Z)).ToArray();
            var (u1, u2) = ((p3[1].X - p3[0].X, p3[1].Y - p3[0].Y, p3[1].Z - p3[0].Z), (p3[2].X - p3[0].X, p3[2].Y - p3[0].Y, p3[2].Z - p3[0].Z));
            var n = (u1.Item2 * u2.Item3 - u1.Item3 * u2.Item2, u1.Item3 * u2.Item1 - u1.Item1 * u2.Item3, u1.Item1 * u2.Item2 - u1.Item2 * u2.Item1);
            if (n.Item2 < 0) n = (-n.Item1, -n.Item2, -n.Item3);
            var length = Math.Sqrt(n.Item1 * n.Item1 + n.Item2 * n.Item2 + n.Item3 * n.Item3);
            if (length < 1e-12)
                continue;
            var unit = (n.Item1 / length, n.Item2 / length, n.Item3 / length);
            var seen = projection.Seen(unit);
            var diffuse = Math.Max(0, ambient + strength * (seen.X * light.X + seen.Y * light.Y + seen.Z * light.Z));
            var gloss = 0.0;
            if (word)
            {
                var centre = (X: corners.Average(p => p.X), Y: Height(corners.Average(p => p.V)), Z: corners.Average(p => p.Z));
                var side = projection.Faces(centre, unit) ? seen : (-seen.X, -seen.Y, -seen.Z);
                diffuse = SurfaceLight(side);
                gloss = SurfaceGloss(side, projection.Towards(centre.X, centre.Y, centre.Z));
            }
            List<(double X, double Y, double V)> triangle = [.. corners.Select(p => (p.X, p.Z, p.V))];
            for (var band = 0; band < bands.Count; band++)
            {
                var (low, high) = bands[band];
                var part = band == 0 ? triangle : Clip(triangle, low, above: true);
                if (band < bands.Count - 1) part = Clip(part, high, above: false);
                if (part.Count < 3)
                    continue;
                var d = string.Concat(part.Select((p, idx) => (idx == 0 ? "M" : "L") + XY(projection.Map(p.X, Height(p.V), p.Y)))) + "Z";
                if (fills[band] is SolidFill solid)
                {
                    var lit = new RgbColor(Math.Min(1, solid.Color.R * diffuse + gloss), Math.Min(1, solid.Color.G * diffuse + gloss), Math.Min(1, solid.Color.B * diffuse + gloss), solid.Color.A);
                    svg.Append($"<path d=\"{d}\"{paint.Fill(new SolidFill(lit), 0, 0, defs)} stroke=\"{lit.ToHex()}\" stroke-width=\"0.5\" stroke-linejoin=\"round\"/>");
                }
                else if (word && fills[band] is GradientFill { Path: null, Stops.Count: > 0 } gradient)
                {
                    svg.Append(FloorGradientFacet(d, gradient, diffuse, gloss, corners, frame));
                }
                else
                {
                    svg.Append($"<path d=\"{d}\"{paint.Fill(fills[band], width * PxPerPt, height * PxPerPt, defs)}/>");
                }
            }
            // The lines of its bands, hidden by what is drawn in front: along the grid, not along the cell's diagonal, and
            // where bands meet.
            if (!lined)
                continue;
            Draw(net.Contours(corners));
            for (var n1 = 0; n1 < 3; n1++)
            {
                var (p, q) = (corners[n1], corners[(n1 + 1) % 3]);
                if (p.X == q.X || p.Z == q.Z)
                    Draw(net.Edge(p, q));
            }
        }
        return svg.ToString();
    }

    /// <summary>
    /// A piece of a surface facet in a linear gradient laid on the floor as on a shape, its top at the last series,
    /// times the facet's light (Word, see SurfaceSeries3D). The place along the gradient is linear across the facet's
    /// plane, so the piece gets an SVG gradient along the facet's direction of change on the chart (exact without
    /// perspective, close for the small facets of a perspective view); it also strokes its edge in that gradient so
    /// that pieces meet without seams.
    /// </summary>
    string FloorGradientFacet(string d, GradientFill gradient, double light, double gloss, (double X, double Z, double V)[] corners, Frame3D frame)
    {
        var projection = frame.Projection;
        // The place along the gradient of a floor point: the floor as a unit square, x to the right, the series axis
        // upwards, and the gradient's angle measured clockwise from the right as on a shape.
        var angle = (gradient.Angle ?? 0) * Math.PI / 180;
        var (cos, sin) = (Math.Cos(angle), Math.Sin(angle));
        var span = Math.Abs(cos) + Math.Abs(sin);
        var t = corners.Select(p => ((p.X / Math.Max(1e-9, frame.W) - 0.5) * cos + (0.5 - p.Z / Math.Max(1e-9, frame.Depth)) * sin) / span + 0.5).ToArray();
        var screen = corners.Select(p => projection.Map(p.X, frame.ValuePos(p.V), p.Z)).ToArray();
        RgbColor Lit(RgbColor c) => new(Math.Min(1, c.R * light + gloss), Math.Min(1, c.G * light + gloss), Math.Min(1, c.B * light + gloss), c.A);
        // t on the chart is a · p + b: a from the facet's two edges.
        var (e1, e2) = ((X: screen[1].X - screen[0].X, Y: screen[1].Y - screen[0].Y), (X: screen[2].X - screen[0].X, Y: screen[2].Y - screen[0].Y));
        var det = e1.X * e2.Y - e1.Y * e2.X;
        var (dt1, dt2) = (t[1] - t[0], t[2] - t[0]);
        var (ax, ay) = Math.Abs(det) < 1e-12 ? (0.0, 0.0) : ((e2.Y * dt1 - e1.Y * dt2) / det, (e1.X * dt2 - e2.X * dt1) / det);
        var a2 = ax * ax + ay * ay;
        if (a2 < 1e-12)
        {
            // Seen edge on, or level along the gradient: the colour at the facet's middle.
            var lit = Lit(GradientColor(gradient.Stops, t.Average()));
            return $"<path d=\"{d}\"{paint.Fill(new SolidFill(lit), 0, 0, defs)} stroke=\"{lit.ToHex()}\" stroke-width=\"0.5\" stroke-linejoin=\"round\"/>";
        }
        // The gradient runs from where t is 0 to where it is 1 along a.
        var (x0, y0) = (screen[0].X - t[0] * ax / a2, screen[0].Y - t[0] * ay / a2);
        var id = paint.NewId("sf");
        defs.Append($"<linearGradient id=\"{id}\" gradientUnits=\"userSpaceOnUse\" x1=\"{Px(x0)}\" y1=\"{Px(y0)}\" x2=\"{Px(x0 + ax / a2)}\" y2=\"{Px(y0 + ay / a2)}\">");
        foreach (var stop in gradient.Stops)
        {
            var c = Lit(stop.Color);
            defs.Append($"<stop offset=\"{Units.Css4(Math.Clamp(stop.Position, 0, 1))}\" stop-color=\"{c.ToHex()}\"{(c.A < 0.999 ? $" stop-opacity=\"{Units.Css4(c.A)}\"" : "")}/>");
        }
        defs.Append("</linearGradient>");
        return $"<path d=\"{d}\" fill=\"url(#{id})\" stroke=\"url(#{id})\" stroke-width=\"0.5\" stroke-linejoin=\"round\"/>";
    }

    /// <summary>The colour of a gradient at <paramref name="at"/> (0 … 1), between its stops in sRGB.</summary>
    static RgbColor GradientColor(List<GradientStop> stops, double at)
    {
        if (at <= stops[0].Position)
            return stops[0].Color;
        for (var k = 1; k < stops.Count; k++)
        {
            if (at > stops[k].Position)
                continue;
            var (a, b) = (stops[k - 1], stops[k]);
            var f = b.Position - a.Position < 1e-12 ? 1 : (at - a.Position) / (b.Position - a.Position);
            return new RgbColor(a.Color.R + (b.Color.R - a.Color.R) * f, a.Color.G + (b.Color.G - a.Color.G) * f, a.Color.B + (b.Color.B - a.Color.B) * f, a.Color.A + (b.Color.A - a.Color.A) * f);
        }
        return stops[^1].Color;
    }

    static string XY((double X, double Y) p) => $"{Px(p.X)} {Px(p.Y)}";

    /// <summary>A thick wall or floor: a box in its c:spPr fill and line, none by default (Word: WallFill).</summary>
    /// <param name="line">The line of the floor.</param>
    string WallSlab(XElement? wall, Projection3D projection, (double X, double Y, double Z) from, (double X, double Y, double Z) to, Outline? line = null)
    {
        var spPr = wall?.Element(Ns.C + "spPr");
        var fill = FillReader.FindFill(spPr) is { } f ? ReadFill(f) : WallFill();
        var outline = line ?? (spPr?.Element(Ns.A + "ln") is { } ln ? OutlineReader.Merge([(ln, colors)]) : null);
        return fill is NoFill && outline is not { Visible: true } ? "" : Box3D(projection, from.X, from.Y, from.Z, to.X, to.Y, to.Z, fill, outline);
    }

    /// <summary>A wall or the floor: its c:spPr fill (shaded) and line, none by default (Word: WallFill).</summary>
    /// <param name="lines">The drawn line of the floor.</param>
    string Wall(XElement? wall, string path, Shine light, string? lines = null)
    {
        var spPr = wall?.Element(Ns.C + "spPr");
        var fill = FillReader.FindFill(spPr) is { } f ? ReadFill(f) : WallFill();
        var outline = lines == null && spPr?.Element(Ns.A + "ln") is { } ln ? OutlineReader.Merge([(ln, colors)]) : null;
        if (fill is NoFill && outline is not { Visible: true })
            return lines ?? "";
        var svg = $"<path d=\"{path}\"{paint.Fill(light.On(fill), width * PxPerPt, height * PxPerPt, defs)}{paint.Stroke(outline, 0, 0, defs)}/>";
        if (light.Shade < 1 && fill is not (SolidFill or GradientFill or PatternFill or NoFill))
            svg += $"<path d=\"{path}\" fill=\"#000\" fill-opacity=\"{Units.Css4(1 - light.Shade)}\"/>";
        return svg + lines;
    }

    /// <summary>
    /// The fill of walls and the floor without one of their own: none, in a Word document's legacy style the plot
    /// area's (scratch/triage/2026-10-14_agents/charts: powertools/CU001, CU009 at style 47 tx1 tinted 95 %).
    /// </summary>
    Fill WallFill() => legacy is { Level: >= 4 } && slide.Presentation.Word ? LegacyPlotArea() : Fill.None;

    /// <summary>A box's visible faces, each in the light its normal catches, the fill laid on its front; each face also strokes its own edge so that they meet without seams.</summary>
    string Box3D(Projection3D projection, double x0, double y0, double z0, double x1, double y1, double z1, Fill fill, Outline? outline)
    {
        if (x1 - x0 < 1e-9 && y1 - y0 < 1e-9)
            return "";
        var shown = new List<LitFace>();
        var skin = Skin.Front(fill, x0, y0, x1, y1);
        var (mx, my, mz) = ((x0 + x1) / 2, (y0 + y1) / 2, (z0 + z1) / 2);
        void Show((double X, double Y, double Z) middle, (double X, double Y, double Z) normal, params (double X, double Y, double Z)[] corners)
        {
            if (projection.Faces(middle, normal))
                shown.Add(new LitFace(corners, BodyLight(projection, middle, normal), skin));
        }
        foreach (var (x, n) in new[] { (x0, -1.0), (x1, 1.0) })
            Show((x, my, mz), (n, 0, 0), (x, y0, z0), (x, y0, z1), (x, y1, z1), (x, y1, z0));
        foreach (var (y, n) in new[] { (y0, -1.0), (y1, 1.0) })
            Show((mx, y, mz), (0, n, 0), (x0, y, z0), (x1, y, z0), (x1, y, z1), (x0, y, z1));
        foreach (var (z, n) in new[] { (z1, 1.0), (z0, -1.0) })
            Show((mx, my, z), (0, 0, n), (x0, y0, z), (x1, y0, z), (x1, y1, z), (x0, y1, z));
        return Body(projection, shown, outline);
    }

    /// <summary>
    /// A cylinder, cone or pyramid filling the bar's box (x0…x1, y0…y1, z0…z1) along its value direction (y for
    /// columns, x for bars). Cones and pyramids taper from <paramref name="solidBase"/> to a point at
    /// <paramref name="apex"/> (value positions); the bar shows the part between its ends. The silhouette of the
    /// round ones is the convex hull of the projected end sections. Every place takes the light of its normal
    /// (BodyLight): a cylinder in a gradient across, a cone in narrow faces from its foot to its point.
    /// </summary>
    string Solid3D(Projection3D projection, double x0, double y0, double z0, double x1, double y1, double z1, Fill fill, Outline? outline,
        string shape, bool columns, double solidBase, double apex)
    {
        var round = shape.StartsWith("cyl", StringComparison.Ordinal) || shape.StartsWith("cone", StringComparison.Ordinal);
        var tapered = !shape.StartsWith("cyl", StringComparison.Ordinal) && Math.Abs(apex - solidBase) >= 1e-12;
        // Local frame: along the value direction from a0 to a1, across (category direction) and depth.
        var (a0, a1) = columns ? (y0, y1) : (x0, x1);
        var (c0, c1) = columns ? (x0, x1) : (y0, y1);
        var (cc, cz) = ((c0 + c1) / 2, (z0 + z1) / 2);
        var (rc, rz) = ((c1 - c0) / 2, (z1 - z0) / 2);
        double Radius(double a) => tapered ? Math.Clamp((apex - a) / (apex - solidBase), 0, 1) : 1;
        // Points and directions of the local frame in the box.
        (double X, double Y, double Z) Model(double a, double across, double depth) => columns ? (across, a, depth) : (a, across, depth);
        (double X, double Y) Map((double X, double Y, double Z) p) => projection.Map(p.X, p.Y, p.Z);
        const int Sides = 64;
        // A section's corners: around a circle, or 0 (low, front), 1 (high, front), 2 (high, back), 3 (low, back) across × depth.
        List<(double X, double Y, double Z)> Section(double a)
        {
            var f = Radius(a);
            return round
                ? [.. Enumerable.Range(0, Sides).Select(k => k * 2 * Math.PI / Sides).Select(t => Model(a, cc + rc * f * Math.Cos(t), cz + rz * f * Math.Sin(t)))]
                : [.. new[] { (-1, -1), (1, -1), (1, 1), (-1, 1) }.Select(s => Model(a, cc + s.Item1 * rc * f, cz + s.Item2 * rz * f))];
        }
        var (bottom, top) = (Section(a0), Section(a1));
        var skin = Skin.Front(fill, x0, y0, x1, y1);
        var svg = new StringBuilder();
        var stroke = outline is { Visible: true } ? paint.Stroke(outline, 0, 0, defs) : null;
        // The end the viewer looks at, if there is one that is more than a point.
        var cap = "";
        foreach (var (end, place, way) in new[] { (bottom, a0, Model(-1, 0, 0)), (top, a1, Model(1, 0, 0)) })
        {
            if (Radius(place) > 1e-6 && projection.Faces(Model(place, cc, cz), way))
                cap = Covered([.. end.Select(Map)], new LitFace(end, BodyLight(projection, Model(place, cc, cz), way), skin), stroke);
        }

        if (round)
        {
            // The way out of the side at an angle around the body: a cone's leans towards its point.
            var lean = tapered ? rc * rz / (apex - solidBase) : 0;
            var middle = (a0 + a1) / 2;
            (double X, double Y, double Z) Normal(double t) => Model(lean, rz * Math.Cos(t), rc * Math.Sin(t));
            (double X, double Y, double Z) Side(double t) => Model(middle, cc + rc * Radius(middle) * Math.Cos(t), cz + rz * Radius(middle) * Math.Sin(t));
            double Angle(double k) => k * 2 * Math.PI / Sides;
            var hull = ConvexHull([.. bottom.Concat(top).Select(Map)]);
            // The visible sides in their order around the body.
            var shown = Enumerable.Range(0, Sides).Select(k => projection.Faces(Side(Angle(k + 0.5)), Normal(Angle(k + 0.5)))).ToArray();
            var first = Enumerable.Range(0, Sides).FirstOrDefault(k => shown[k] && !shown[(k + Sides - 1) % Sides]);
            var sides = Enumerable.Range(first, Sides).TakeWhile(k => shown[k % Sides]).ToList();
            Shine Light(double t) => BodyLight(projection, Side(t), Normal(t));
            if (sides.Count > 0 && fill is SolidFill solid && !tapered)
            {
                // Straight sides: the light changes across the body only.
                var (from, to) = (Map(Model(a0, cc, cz)), Map(Model(a1, cc, cz)));
                var way = (X: to.Y - from.Y, Y: from.X - to.X);
                var size = Math.Sqrt(way.X * way.X + way.Y * way.Y);
                way = size < 1e-6 ? (1, 0) : (way.X / size, way.Y / size);
                var centre = Map(Model(middle, cc, cz));
                var places = Enumerable.Range(sides[0], sides.Count + 1).Where((_, i) => i % 2 == 0 || i == sides.Count).Select(k => Angle(k)).Select(t =>
                {
                    var p = Map(Side(t));
                    return (At: (p.X - centre.X) * way.X + (p.Y - centre.Y) * way.Y, Color: Light(t).On(solid.Color));
                }).OrderBy(p => p.At).ToList();
                var (low, wide) = (places[0].At, Math.Max(1e-6, places[^1].At - places[0].At));
                var id = paint.NewId("cyl");
                defs.Append($"<linearGradient id=\"{id}\" gradientUnits=\"userSpaceOnUse\" x1=\"{Px(centre.X + way.X * low)}\" y1=\"{Px(centre.Y + way.Y * low)}\" x2=\"{Px(centre.X + way.X * (low + wide))}\" y2=\"{Px(centre.Y + way.Y * (low + wide))}\">"
                    + Stops(places.Select(p => new GradientStop((p.At - low) / wide, p.Color))) + "</linearGradient>");
                svg.Append($"<path d=\"{PathOf(hull)}\" fill=\"url(#{id})\"/>");
            }
            else
            {
                // Each side with all that follow it, which cover it again but for its own place: no seams between them.
                for (var i = 0; i < sides.Count; i++)
                {
                    var rest = sides.Skip(i).Append(sides[^1] + 1).Select(k => k % Sides).ToList();
                    var face = new LitFace([bottom[rest[0]], bottom[rest[1]], top[rest[1]], top[rest[0]]], Light(Angle(sides[i] + 0.5)), skin);
                    svg.Append(Covered([.. face.Corners.Select(Map)], face, null, [.. rest.Select(k => Map(bottom[k])), .. rest.AsEnumerable().Reverse().Select(k => Map(top[k]))]));
                }
            }
            if (stroke != null)
                svg.Append($"<path d=\"{PathOf(hull)}\" fill=\"none\"{stroke}/>");
            return svg.Append(cap).ToString();
        }

        // Pyramids (and cut pyramids): the faces towards the viewer, seen when their (tilted) outward normal points there.
        var inside = Model((a0 + a1) / 2, cc, cz);
        foreach (var (i, j) in new[] { (1, 2), (3, 0), (2, 3), (0, 1) })
        {
            var (p0, p1, p2) = (bottom[i], bottom[j], top[j]);
            var (e1, e2) = ((X: p1.X - p0.X, Y: p1.Y - p0.Y, Z: p1.Z - p0.Z), (X: p2.X - p0.X, Y: p2.Y - p0.Y, Z: p2.Z - p0.Z));
            if (Radius(a0) < 1e-9)
                e1 = (top[j].X - top[i].X, top[j].Y - top[i].Y, top[j].Z - top[i].Z);
            var normal = (X: e1.Y * e2.Z - e1.Z * e2.Y, Y: e1.Z * e2.X - e1.X * e2.Z, Z: e1.X * e2.Y - e1.Y * e2.X);
            if (normal.X * (p0.X - inside.X) + normal.Y * (p0.Y - inside.Y) + normal.Z * (p0.Z - inside.Z) < 0)
                normal = (-normal.X, -normal.Y, -normal.Z);
            var middle = ((bottom[i].X + top[j].X) / 2, (bottom[i].Y + top[j].Y) / 2, (bottom[i].Z + top[j].Z) / 2);
            if (projection.Faces(p0, normal))
                svg.Append(Facet(projection, new LitFace([bottom[i], bottom[j], top[j], top[i]], BodyLight(projection, middle, normal), skin), outline));
        }
        return svg.Append(cap).ToString();
    }

    /// <summary>The convex hull of points (monotone chain), counterclockwise in screen coordinates.</summary>
    static List<(double X, double Y)> ConvexHull(List<(double X, double Y)> points)
    {
        var sorted = points.Distinct().OrderBy(p => p.X).ThenBy(p => p.Y).ToList();
        if (sorted.Count < 3)
            return sorted;
        static double Cross((double X, double Y) o, (double X, double Y) a, (double X, double Y) b) => (a.X - o.X) * (b.Y - o.Y) - (a.Y - o.Y) * (b.X - o.X);
        var hull = new List<(double X, double Y)>();
        foreach (var pass in new[] { sorted, Enumerable.Reverse(sorted).ToList() })
        {
            var start = hull.Count;
            foreach (var p in pass)
            {
                while (hull.Count >= start + 2 && Cross(hull[^2], hull[^1], p) <= 0)
                    hull.RemoveAt(hull.Count - 1);
                hull.Add(p);
            }
            hull.RemoveAt(hull.Count - 1);
        }
        return hull;
    }
}
