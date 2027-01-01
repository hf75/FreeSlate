using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// 3D charts without right-angle axes (catalog: chart.threeD): a perspective camera and the 3D pie. Measured on
/// probes of boxes and pies at many rotations and fields of view: the camera looks at the plot box's centre with a
/// focal length that makes the field of view (perspective / 2 degrees) span the plot box's height; the scene is
/// turned by rotY about the vertical and then by rotX about the horizontal; the drawn geometry, enlarged by 2.5 %,
/// is moved and scaled so that its projection is centred in the plot box and fills it.
/// </summary>
public sealed partial class ChartRenderer
{
    /// <summary>The perspective camera of a 3D chart: model points (y up, z away from the viewer) to points on the chart.</summary>
    sealed class Perspective
    {
        readonly double cosY, sinY, cosX, sinX;
        double focal, centerX, centerY, scale = 1, offsetX, offsetY;

        public Perspective(double rotX, double rotY)
        {
            (sinY, cosY) = Math.SinCos(rotY * Math.PI / 180);
            (sinX, cosX) = Math.SinCos(rotX * Math.PI / 180);
        }

        /// <summary>A model point turned into view space (yaw, then pitch); x right, y up, z away from the viewer.</summary>
        public (double X, double Y, double Z) View(double x, double y, double z)
        {
            var (vx, vz) = (x * cosY + z * sinY, -x * sinY + z * cosY);
            return (vx, y * cosX + vz * sinX, -y * sinX + vz * cosX);
        }

        /// <summary>A view-space point back in (centred) model space.</summary>
        public (double X, double Y, double Z) ToModel((double X, double Y, double Z) v)
        {
            var (y, vz) = (v.Y * cosX - v.Z * sinX, v.Y * sinX + v.Z * cosX);
            return (v.X * cosY - vz * sinY, y, v.X * sinY + vz * cosY);
        }

        /// <summary>A view-space direction (a normal) of a model direction.</summary>
        public (double X, double Y, double Z) Direction(double x, double y, double z) => View(x, y, z);

        public (double X, double Y) Project((double X, double Y, double Z) v)
        {
            var depth = Math.Max(1e-6, scale * v.Z + 1);
            return (centerX + focal * (scale * v.X + offsetX) / depth, centerY - focal * (scale * v.Y + offsetY) / depth);
        }

        public (double X, double Y) Map(double x, double y, double z) => Project(View(x, y, z));

        /// <summary>How many points on the chart a unit of the scene measures at a view-space point's distance.</summary>
        public double ScaleAt((double X, double Y, double Z) v) => focal * scale / Math.Max(1e-6, scale * v.Z + 1);

        /// <summary>The camera position in view space: the point every viewing ray starts from.</summary>
        public (double X, double Y, double Z) Eye => (-offsetX / scale, -offsetY / scale, -1 / scale);

        /// <summary>
        /// Places the camera: the view-space points <paramref name="volume"/> (already enlarged) are projected centred in
        /// the plot box and as large as it allows; <paramref name="fieldOfView"/> in degrees (at least 0.1). With
        /// <paramref name="eachWay"/> the two ways are fitted on their own: the camera's place across is where the
        /// projection centred across fills the box's width, its place up and down where the projection centred up and
        /// down fills the height, and the camera backs off along its axis, keeping both places, to the farther of the
        /// two distances times <paramref name="backOff"/>; the projection is then off centre the way it does not fill.
        /// </summary>
        public void Fit(IReadOnlyList<(double X, double Y, double Z)> volume, Box plot, double fieldOfView, bool eachWay = false, double backOff = 1)
        {
            centerX = plot.X + plot.W / 2;
            centerY = plot.Y + plot.H / 2;
            focal = plot.H / 2 / Math.Tan(Math.Max(0.1, fieldOfView) * Math.PI / 360);
            var nearest = volume.Min(v => v.Z);
            var limit = nearest < 0 ? 0.98 / -nearest : 1e6;
            // The projection's extent and centre, and how fast the centre moves with the offsets: a point moves
            // focal / depth per unit, the centre by the mean of its two outermost points.
            (double W, double H, double Cx, double Cy, double Rx, double Ry) Extent()
            {
                double x0 = double.MaxValue, x1 = double.MinValue, y0 = double.MaxValue, y1 = double.MinValue;
                double dx0 = 1, dx1 = 1, dy0 = 1, dy1 = 1;
                foreach (var v in volume)
                {
                    var depth = Math.Max(1e-6, scale * v.Z + 1);
                    var (px, py) = Project(v);
                    if (px < x0) (x0, dx0) = (px, depth);
                    if (px > x1) (x1, dx1) = (px, depth);
                    if (py < y0) (y0, dy0) = (py, depth);
                    if (py > y1) (y1, dy1) = (py, depth);
                }
                return (x1 - x0, y1 - y0, (x0 + x1) / 2, (y0 + y1) / 2, focal * (1 / dx0 + 1 / dx1) / 2, focal * (1 / dy0 + 1 / dy1) / 2);
            }
            void Centre(bool across = true, bool up = true)
            {
                // Newton steps: near the camera the centre moves much faster than focal per unit.
                for (var i = 0; i < 40; i++)
                {
                    var (_, _, cx, cy, rx, ry) = Extent();
                    var (ex, ey) = (across ? cx - centerX : 0, up ? cy - centerY : 0);
                    if (Math.Abs(ex) < 1e-4 && Math.Abs(ey) < 1e-4)
                        break;
                    offsetX -= ex / rx;
                    offsetY += ey / ry;
                }
            }
            // The fill grows with the scale (the camera comes closer): bisect for the largest scale filling the box.
            void Bisect(Func<double> fill, double hi)
            {
                double lo = 0;
                scale = hi;
                while (fill() < 1 && hi < limit)
                {
                    lo = hi;
                    hi = Math.Min(limit, hi * 2);
                    scale = hi;
                }
                for (var i = 0; i < 60; i++)
                {
                    scale = (lo + hi) / 2;
                    if (fill() > 1) hi = scale; else lo = scale;
                }
                scale = lo > 0 ? lo : hi;
                fill();
            }
            if (!eachWay)
            {
                Bisect(() =>
                {
                    (offsetX, offsetY) = (0, 0);
                    Centre();
                    var (w, h, _, _, _, _) = Extent();
                    return Math.Max(w / plot.W, h / plot.H);
                }, Math.Min(limit, 1));
                return;
            }
            // The width does not depend on the place up and down, nor the height on the place across.
            Bisect(() =>
            {
                offsetX = 0;
                Centre(up: false);
                return Extent().W / plot.W;
            }, Math.Min(limit, 1));
            var (across, wide) = (offsetX / scale, scale);
            Bisect(() =>
            {
                offsetY = 0;
                Centre(across: false);
                return Extent().H / plot.H;
            }, Math.Min(limit, 1));
            var (up, tall) = (offsetY / scale, scale);
            scale = Math.Min(wide, tall) / backOff;
            (offsetX, offsetY) = (across * scale, up * scale);
        }
    }

    // The light no face of a chart in space is without.
    const double Ambient = 0.394;

    /// <summary>
    /// The light of pies in space: 0.394 and 0.75 times the cosine between a face's normal and the light, which comes from
    /// the upper left in front, (−1, 1, −1) / √3 as the camera sees it, however the pie is turned; and the white of a
    /// gloss, 0.35 times the 38th power of the cosine between the normal and the direction halfway between the light and the viewer
    /// (measured in Excel on 3,186 places of twelve pies between 0 and 90° of elevation: half of them within 0.4 of 255).
    /// </summary>
    static Shine PieLight((double X, double Y, double Z) normal, (double X, double Y, double Z) viewer)
    {
        const double Light = 0.57735;
        var facing = (-normal.X + normal.Y - normal.Z) * Light;
        var half = (X: viewer.X - Light, Y: viewer.Y + Light, Z: viewer.Z - Light);
        var length = Math.Sqrt(half.X * half.X + half.Y * half.Y + half.Z * half.Z);
        var cosine = length < 1e-9 ? 0 : (normal.X * half.X + normal.Y * half.Y + normal.Z * half.Z) / length;
        return new Shine(Ambient + 0.75 * Math.Max(0, facing), cosine <= 0 ? 0 : 0.35 * Math.Pow(cosine, 38));
    }

    /// <summary>
    /// A 3D pie: a disk 0.24 of its radius thick (times hPercent), its slices clockwise from the back starting at
    /// rotY, tilted by rotX; exploded slices move out by their explosion and show their cut faces. Every face takes the light
    /// its normal catches (PieLight), so the side darkens from the left to the right. Slices keep their outline, a bar
    /// along their edges whose width counts 1.155 radii to the plot area's (measured in Excel on lines of 3 to 12 pt
    /// around pies in charts of 120 to 480 pt).
    /// </summary>
    string Pie3D(ChartGroup group, Box outer, View3D view)
    {
        var series = group.Series.FirstOrDefault();
        if (series == null)
            return "";
        var values = series.Values.Select(v => Math.Abs(v ?? 0)).ToList();
        var total = values.Sum();
        if (total <= 0)
            return "";
        var thickness = 0.24 * (view.HeightPercent ?? 100) / 100;
        var seriesExplosion = (ChartModel.Number(series.Element, "explosion") ?? 0) / 100;
        double Explosion(int i) => series.Points.TryGetValue(i, out var dPt) && ChartModel.Number(dPt, "explosion") is { } e ? e / 100 : seriesExplosion;

        // Slices: start and end angle (degrees clockwise from the back, as seen from above) and their offset. A value of zero has
        // a label, too, on the ray between its neighbors, an empty one has none (measured in Excel).
        var slices = new List<(int Index, double Start, double End, double Dx, double Dz)>();
        var zeros = new List<(int Index, double Start, double End, double Dx, double Dz)>();
        var angle = view.RotY;
        for (var i = 0; i < values.Count; i++)
        {
            if (series.Values[i] == null)
                continue;
            var sweep = values[i] / total * 360;
            if (group.Backwards)
                angle -= sweep;
            var middle = (angle + sweep / 2) * Math.PI / 180;
            var e = Explosion(i);
            (sweep > 0 ? slices : zeros).Add((i, angle, angle + sweep, e * Math.Sin(middle), e * Math.Cos(middle)));
            if (!group.Backwards)
                angle += sweep;
        }
        (double X, double Y, double Z) Rim(double degrees, double y, (double Dx, double Dz) offset) =>
            (Math.Sin(degrees * Math.PI / 180) + offset.Dx, y, Math.Cos(degrees * Math.PI / 180) + offset.Dz);

        // The camera fits the whole disk, as wide as the farthest exploded slice reaches, enlarged by 2.5 %. In Word
        // slices that cast a shadow (an outer shadow of their own, their series' or their style's) add a disc 1.0896
        // times as wide at the pie's bottom face, whatever the shadow (measured with docx/local/p3x-*, p3s-*: a pie of
        // style 18 seen from above 152.52 pt in radius in a plot 332.34 pt high, 161.5 pt without the shadow, with a
        // glow instead or in style 2, alike with shadows blurred 0 to 80000, 0 to 46000 EMU away and to the right, the
        // pie turned or exploded; from rotX 60 its front sets the bottom margin; LibreOffice's writerfilter-dmapper/
        // chart-zorder; powertools/CU002, CU014: an empty a:effectLst on each point, the pie alone).
        var camera = new Perspective(view.RotX, 0);
        var volume = new List<(double X, double Y, double Z)>();
        var reach = (1 + slices.Max(s => Math.Sqrt(s.Dx * s.Dx + s.Dz * s.Dz))) * 1.025;
        var disc = slide.Presentation.Word && slices.Any(s => PointEffects(series, s.Index)?.Element(Ns.A + "outerShdw") != null) ? reach / 1.025 * 1.0896 : 0;
        for (var k = 0; k < 72; k++)
        {
            var (sin, cos) = Math.SinCos(k * Math.PI / 36);
            foreach (var y in new[] { thickness / 2, -thickness / 2 })
                volume.Add(camera.View(sin * reach, y * 1.025, cos * reach));
            if (disc > 0)
                volume.Add(camera.View(sin * disc, -thickness / 2, cos * disc));
        }
        // Data labels that may go outside leave the pie the share of its room that a flat one has (measured in Excel in charts of
        // twelve sizes, seen from 30 and 55 degrees: xlsx/print/c-pielabels3d).
        var labelled = Enumerable.Range(0, series.Values.Count).Select(i => DataLabel(group, series, i))
            .FirstOrDefault(l => l != null && (l.Position ?? "bestFit") is "bestFit" or "outEnd");
        double Left(double side) => labelled != null && PlotLayout() == null ? Math.Max(1, PieLabelShare * side - 2 * PieLabelMargin) : side;
        var fitted = new Box(outer.X + (outer.W - Left(outer.W)) / 2, outer.Y + (outer.H - Left(outer.H)) / 2, Left(outer.W), Left(outer.H));
        // That room is the plot area, whose fill and line show behind the pie (measured in PowerPoint: LibreOffice's 100610, five pies).
        solidGround = fitted;
        camera.Fit(volume, fitted, view.Perspective / 2, eachWay: true);
        var scene = new PieScene(camera) { LineUnit = 1.155 * Math.Max(1, outer.W) };
        var topUp = scene.Faces((0, thickness / 2, 0), (0, 1, 0));
        var capY = topUp ? thickness / 2 : -thickness / 2;
        var capNormal = camera.Direction(0, topUp ? 1 : -1, 0);

        // Lines with gaps or gradients stay lines on the page; a body without lines closes the seams between its faces.
        string Stroke(Outline? outline, RgbColor color) =>
            outline is not { Visible: true } ? color.A < 0.999 ? "" : $" stroke=\"{color.ToHex()}\" stroke-width=\"0.5\" stroke-linejoin=\"round\""
            : IsSolidLine(outline) ? "" : paint.Stroke(outline, 0, 0, defs);
        Shine Light((double X, double Y, double Z) point, (double X, double Y, double Z) normal) =>
            PieLight(camera.Direction(normal.X, normal.Y, normal.Z), scene.Towards(point.X, point.Y, point.Z));
        // A slice's fill, laid on its top.
        Skin SkinOf((int Index, double Start, double End, double Dx, double Dz) s, Fill fill)
        {
            var edge = Angles(s.Start, s.End, 2).Select(a => Rim(a, 0, (s.Dx, s.Dz))).Append((s.Dx, 0, s.Dz)).ToList();
            return Skin.Top(fill, edge.Min(p => p.Item1), edge.Min(p => p.Item3), edge.Max(p => p.Item1), edge.Max(p => p.Item3));
        }

        // The parts of a slice's rim whose side the eye sees, and the others.
        List<(double From, double To, bool Shown)> Parts((int Index, double Start, double End, double Dx, double Dz) s)
        {
            bool Shown(double a) => scene.Faces(Rim(a, 0, (s.Dx, s.Dz)), (Math.Sin(a * Math.PI / 180), 0, Math.Cos(a * Math.PI / 180)));
            var parts = new List<(double From, double To, bool Shown)>();
            var steps = Math.Max(2, (int)Math.Ceiling((s.End - s.Start) / 5));
            var (from, shown) = (s.Start, Shown(s.Start + 1e-6));
            for (var k = 1; k <= steps; k++)
            {
                var a = s.Start + (s.End - s.Start) * k / steps;
                var now = Shown(k == steps ? a - 1e-6 : a);
                if (now == shown)
                    continue;
                double lo = s.Start + (s.End - s.Start) * (k - 1) / steps, hi = a;
                for (var i = 0; i < 30; i++)
                {
                    var middle = (lo + hi) / 2;
                    if (Shown(middle) == shown) lo = middle; else hi = middle;
                }
                parts.Add((from, lo, shown));
                (from, shown) = (lo, now);
            }
            parts.Add((from, s.End, shown));
            return parts;
        }
        static List<double> Angles(double from, double to, double step)
        {
            var n = Math.Max(1, (int)Math.Ceiling((to - from) / step));
            return [.. Enumerable.Range(0, n + 1).Select(k => from + (to - from) * k / n)];
        }

        string Side((int Index, double Start, double End, double Dx, double Dz) s, Skin skin, Outline? outline)
        {
            var svg = new StringBuilder();
            foreach (var (a0, a1, shown) in Parts(s))
            {
                if (!shown || a1 - a0 < 1e-6)
                    continue;
                var angles = Angles(a0, a1, 2);
                var polygon = angles.Select(a => Rim(a, thickness / 2, (s.Dx, s.Dz))).Concat(angles.AsEnumerable().Reverse().Select(a => Rim(a, -thickness / 2, (s.Dx, s.Dz))))
                    .Select(p => camera.Map(p.X, p.Y, p.Z)).ToList();
                // The light changes with the normal, whose place across the pie runs from one end of the part to the other,
                // and with it the place in a gradient.
                var stops = Angles(a0, a1, 6).Select(a => (Place: Rim(a, 0, (s.Dx, s.Dz)), Normal: (Math.Sin(a * Math.PI / 180), 0.0, Math.Cos(a * Math.PI / 180))))
                    .Select(p => (camera.Map(p.Place.X, p.Place.Y, p.Place.Z).X, Color: Light(p.Place, p.Normal).On(skin.At(p.Place)))).OrderBy(p => p.X).ToList();
                var (left, wide) = (stops[0].X, Math.Max(1e-6, stops[^1].X - stops[0].X));
                var id = paint.NewId("pie");
                defs.Append($"<linearGradient id=\"{id}\" gradientUnits=\"userSpaceOnUse\" x1=\"{Px(left)}\" y1=\"0\" x2=\"{Px(left + wide)}\" y2=\"0\">"
                    + Stops(stops.Select(p => new GradientStop((p.X - left) / wide, p.Color))) + "</linearGradient>");
                svg.Append($"<path d=\"{PathOf(polygon)}\" fill=\"url(#{id})\"{(outline is { Visible: true } ? Stroke(outline, stops[0].Color) : "")}/>");
            }
            return svg.ToString();
        }

        string Cuts((int Index, double Start, double End, double Dx, double Dz) s, Skin skin, Outline? outline)
        {
            // The two radial faces of a slice standing apart.
            var svg = new StringBuilder();
            foreach (var a in new[] { s.Start, s.End })
            {
                var (normal, middle) = (CutNormal(s, a), Rim(a, 0, (s.Dx, s.Dz)));
                middle = ((middle.X + s.Dx) / 2, 0, (middle.Z + s.Dz) / 2);
                if (!scene.Faces(middle, normal))
                    continue;
                var corners = new[]
                {
                    (s.Dx, thickness / 2, s.Dz), Rim(a, thickness / 2, (s.Dx, s.Dz)), Rim(a, -thickness / 2, (s.Dx, s.Dz)), (s.Dx, -thickness / 2, s.Dz),
                };
                // Office lights the cuts as if they faced into their slice (measured: those facing right are light, those facing left dark).
                var light = Light(middle, (-normal.X, -normal.Y, -normal.Z));
                svg.Append(Covered([.. corners.Select(p => camera.Map(p.Item1, p.Item2, p.Item3))], new LitFace(corners, light, skin), Stroke(outline, light.On(skin.At(middle)))));
            }
            return svg.ToString();
        }

        // The way out of a slice through its cut at an angle: back at its start, on at its end.
        static (double X, double Y, double Z) CutNormal((int Index, double Start, double End, double Dx, double Dz) s, double angle)
        {
            var (sin, cos) = Math.SinCos(angle * Math.PI / 180);
            return angle == s.Start ? (-cos, 0, sin) : (cos, 0, -sin);
        }

        string Cap((int Index, double Start, double End, double Dx, double Dz) s, Skin skin, Outline? outline)
        {
            var corners = Angles(s.Start, s.End, 2).Select(a => Rim(a, capY, (s.Dx, s.Dz))).Prepend((s.Dx, capY, s.Dz)).ToList();
            var points = corners.Select(p => camera.Map(p.Item1, p.Item2, p.Item3)).ToList();
            if (skin.Fill is SolidFill solid)
            {
                var middle = Light((0, capY, 0), (0, topUp ? 1 : -1, 0)).On(solid.Color);
                return $"<path d=\"{PathOf(points)}\"{CapFill(solid.Color, middle)}{Stroke(outline, middle)}/>";
            }
            var centre = (corners.Average(p => p.Item1), capY, corners.Average(p => p.Item3));
            return Covered(points, new LitFace(corners, Light(centre, (0, topUp ? 1 : -1, 0)), skin), outline is { Visible: true } ? Stroke(outline, RgbColor.Black) : null);
        }

        // The gloss changes over the top as the way to the eye does: a gradient along the way it changes most.
        string CapFill(RgbColor color, RgbColor middle)
        {
            double Gloss(double x, double z) => PieLight(capNormal, scene.Towards(x, capY, z)).Gloss;
            var (dx, dz) = (Gloss(0.5, 0) - Gloss(-0.5, 0), Gloss(0, 0.5) - Gloss(0, -0.5));
            var change = Math.Sqrt(dx * dx + dz * dz);
            if (change < 1.0 / 255)
                return paint.Fill(new SolidFill(middle), 0, 0, defs);
            (dx, dz) = (dx / change, dz / change);
            var (from, to) = (camera.Map(-dx, capY, -dz), camera.Map(dx, capY, dz));
            var id = paint.NewId("pie");
            defs.Append($"<linearGradient id=\"{id}\" gradientUnits=\"userSpaceOnUse\" x1=\"{Px(from.X)}\" y1=\"{Px(from.Y)}\" x2=\"{Px(to.X)}\" y2=\"{Px(to.Y)}\">");
            for (var k = 0; k <= 8; k++)
            {
                var t = k / 4.0 - 1;
                var c = Light((dx * t, capY, dz * t), (0, topUp ? 1 : -1, 0)).On(color);
                var at = camera.Map(dx * t, capY, dz * t);
                var along = ((at.X - from.X) * (to.X - from.X) + (at.Y - from.Y) * (to.Y - from.Y)) / Math.Max(1e-9, (to.X - from.X) * (to.X - from.X) + (to.Y - from.Y) * (to.Y - from.Y));
                defs.Append($"<stop offset=\"{Units.Css4(along)}\" stop-color=\"{c.ToHex()}\"{(c.A < 0.999 ? $" stop-opacity=\"{Units.Css4(c.A)}\"" : "")}/>");
            }
            defs.Append("</linearGradient>");
            return $" fill=\"url(#{id})\"";
        }

        // The bars along the edges of a slice: those beside it, to be drawn under its faces, and those on them.
        (string Beside, string On) Bars((int Index, double Start, double End, double Dx, double Dz) s, Outline outline, bool apart)
        {
            var lines = LinesOf(scene, outline);
            var (offset, up) = ((s.Dx, s.Dz), topUp ? 1.0 : -1.0);
            var on = new StringBuilder();
            static (double X, double Y, double Z) Out(double a, double sign = 1) => (Math.Sin(a * Math.PI / 180) * sign, 0, Math.Cos(a * Math.PI / 180) * sign);
            foreach (var (a0, a1, shown) in Parts(s))
            {
                if (a1 - a0 < 1e-6)
                    continue;
                var angles = Angles(a0, a1, 2);
                on.Append(lines.Curve([.. angles.Select(a => Rim(a, capY, offset))], i => Out(angles[i], -1), alone: !shown));
                if (!shown)
                    continue;
                on.Append(lines.Curve([.. angles.Select(a => Rim(a, capY, offset))], _ => (0, -up, 0), alone: false));
                on.Append(lines.Curve([.. angles.Select(a => Rim(a, -capY, offset))], _ => (0, up, 0), alone: true));
                // Where the side turns away from the eye.
                foreach (var a in new[] { a0, a1 }.Where(a => a != s.Start && a != s.End))
                    on.Append(lines.Curve([Rim(a, capY, offset), Rim(a, -capY, offset)], _ => Out(a, -1), alone: true, hidden: true));
            }
            var whole = s.End - s.Start > 359.99;
            foreach (var a in whole ? [] : new[] { s.Start, s.End })
            {
                var outward = CutNormal(s, a);
                (double X, double Y, double Z) inward = (-outward.X, 0, -outward.Z);
                (double X, double Y, double Z) centre = (s.Dx, capY, s.Dz), under = (s.Dx, -capY, s.Dz), rim = Rim(a, capY, offset), foot = Rim(a, -capY, offset);
                var cut = apart && scene.Faces(((centre.X + rim.X) / 2, 0, (centre.Z + rim.Z) / 2), outward);
                var side = scene.Faces(Rim(a, 0, offset), Out(a));
                on.Append(lines.Edge(centre, rim, inward, alone: apart && !cut));
                if (!apart)
                    on.Append(lines.Edge(centre, rim, outward, alone: false));
                if (side)
                {
                    on.Append(lines.Edge(rim, foot, inward, alone: apart && !cut));
                    if (!apart)
                        on.Append(lines.Edge(rim, foot, outward, alone: false));
                }
                if (!cut)
                    continue;
                on.Append(lines.Edge(centre, rim, (0, -up, 0), alone: false)).Append(lines.Edge(under, foot, (0, up, 0), alone: true));
                on.Append(lines.Edge(rim, foot, Out(a, -1), alone: !side)).Append(lines.Edge(centre, under, Out(a), alone: true));
            }
            return (Inked(lines.Outside, outline), Inked(on.ToString(), outline));
        }

        var svg = new StringBuilder();
        var exploded = slices.Any(s => Math.Abs(s.Dx) + Math.Abs(s.Dz) > 1e-9);
        // Far slices first; without explosion all sides go before all tops (tops never hide behind sides).
        var ordered = slices.OrderByDescending(s => camera.View(s.Dx + Math.Sin((s.Start + s.End) / 2 * Math.PI / 180) / 2, 0,
            s.Dz + Math.Cos((s.Start + s.End) / 2 * Math.PI / 180) / 2).Z).ToList();
        var tops = new StringBuilder();
        var (beside, over) = (new StringBuilder(), new StringBuilder());
        foreach (var s in ordered)
        {
            var skin = SkinOf(s, PointFill(group, series, s.Index));
            var outline = PointOutline(series, s.Index);
            var bars = IsSolidLine(outline) ? Bars(s, outline!, exploded) : default;
            if (exploded)
            {
                svg.Append(bars.Beside).Append(Cuts(s, skin, outline)).Append(Side(s, skin, outline)).Append(Cap(s, skin, outline)).Append(bars.On);
                continue;
            }
            svg.Append(Side(s, skin, outline));
            tops.Append(Cap(s, skin, outline));
            beside.Append(bars.Beside);
            over.Append(bars.On);
        }
        if (!exploded)
            svg.Insert(0, beside).Append(tops).Append(over);
        if (topUp)
            svg.Insert(0, PieCasts(series, slices, -thickness / 2, camera));

        foreach (var s in slices)
        {
            svg.Append(SliceSpot(series, s.Index, s.Start, s.End - s.Start, 0, (angle, way) =>
            {
                var (sin, cos) = Math.SinCos(angle * Math.PI / 180);
                var p = camera.Map(sin * way + s.Dx, capY, cos * way + s.Dz);
                return (p.X, p.Y);
            }));
        }
        svg.Append(UnseenSlices(group, (unseen, i, from, sweep) => SliceSpot(unseen, i, from, sweep, 0, (angle, way) =>
        {
            var (sin, cos) = Math.SinCos(angle * Math.PI / 180);
            var p = camera.Map(sin * way, capY, cos * way);
            return (p.X, p.Y);
        })));

        // Data labels go by their slices as they lie on the page.
        var texts = new List<PieText>();
        foreach (var s in slices.Concat(zeros).OrderBy(s => s.Index))
        {
            if (DataLabel(group, series, s.Index) is { } spec)
                PieLabel(spec, series, s.Index, series.Values[s.Index] ?? 0, total, SolidSlice(camera, capY, s.Start, s.End - s.Start, (s.Dx, s.Dz)), texts);
        }
        DrawBeside(texts);
        return svg.ToString();
    }

    /// <summary>A slice of a pie in space, moved out by so much, as the camera shows it from the side its face is on.</summary>
    static PieSlice SolidSlice(Perspective camera, double face, double start, double sweep, (double X, double Z) moved)
    {
        (double X, double Y) At(double angle, double way, double y)
        {
            var (sin, cos) = Math.SinCos(angle * Math.PI / 180);
            var p = camera.Map(sin * way + moved.X, y, cos * way + moved.Z);
            return (p.X, p.Y);
        }
        (double X, double Y) Way((double X, double Y) from, (double X, double Y) to) => (to.X - from.X, to.Y - from.Y);
        var (middle, half) = (start + sweep / 2, HalfSweep(sweep));
        var (tip, under) = (At(0, 0, face), At(0, 0, -face));
        var near = Enumerable.Range(0, 72).Select(k => At(k * 5, 1, face)).ToList();
        var far = Enumerable.Range(0, 72).Select(k => At(k * 5, 1, -face)).ToList();
        // The half of an ellipse above or below the widest place of a rim.
        (double Y, double Rx, double Ry) HalfOf(List<(double X, double Y)> rim, bool above)
        {
            var (left, right) = (rim.MinBy(p => p.X), rim.MaxBy(p => p.X));
            var y = (left.Y + right.Y) / 2;
            return (y, (right.X - left.X) / 2, Math.Max(1e-6, above ? y - rim.Min(p => p.Y) : rim.Max(p => p.Y) - y));
        }
        var upper = near.Min(p => p.Y) <= far.Min(p => p.Y) ? near : far;
        var lower = near.Max(p => p.Y) >= far.Max(p => p.Y) ? near : far;
        return new PieSlice(tip, Way(tip, At(middle, 1, face)), At(middle, 0.5, face), Way(tip, At(middle - half, 1, face)), Way(tip, At(middle + half, 1, face)), middle, sweep,
            new PieOutline(tip.X, tip.Y, HalfOf(upper, true), HalfOf(lower, false)))
        {
            Below = (under, Way(under, At(middle, 1, -face))),
            Rim = ((near.Min(p => p.X) + near.Max(p => p.X)) / 2, (near.Min(p => p.Y) + near.Max(p => p.Y)) / 2, (near.Max(p => p.X) - near.Min(p => p.X)) / 2, (near.Max(p => p.Y) - near.Min(p => p.Y)) / 2),
        };
    }
}
