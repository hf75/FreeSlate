using System.Globalization;
using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Html;

namespace FreeSlate.Pptx;

/// <summary>
/// The body of a 3D shape (catalog: effect.shape3d): the top bevel between the outline (behind) and the front face
/// (in the shape's plane), the extrusion behind it, the bottom bevel and the back face, and the contour around the
/// body's rims and edges. Faces are turned and projected by the camera, sorted back to front and lit by
/// <see cref="Lighting"/>. Outlines are kept in the shape's own pixels (local) and mapped into the scene (relative to
/// the box center, turned and flipped in the plane); output is in the pixels of the shape's unturned box. The front
/// face itself is drawn by the caller.
/// </summary>
sealed class Solid(Camera camera, Lighting lighting, double w, double h, double rotation, bool flipH, bool flipV)
{
    readonly Matrix plane = Matrix.Rotate(camera.TurnsPicture ? 0 : rotation).Then(Matrix.Scale(flipH ? -1 : 1, flipV ? -1 : 1)).Then(Matrix.Translate(-w / 2, -h / 2));
    readonly List<Painted> faces = [];
    readonly StringBuilder defs = new();
    readonly StringBuilder contour = new();
    RgbColor contourColor = RgbColor.Black;
    static int gradients;

    /// <summary>
    /// A painted piece of the body at its depth: its paint (SVG attributes) and its outline (path data). Pieces that let as much
    /// through as each other are painted opaque and then made translucent as one picture, so that neither their seams nor those behind
    /// them show; the ones seen from <paramref name="Within"/> are another picture, behind them. One with a <paramref name="Markup"/>
    /// is that.
    /// </summary>
    readonly record struct Painted(double Depth, string Style, string Path, double Opacity = 1, bool Within = false, string? Markup = null);

    (double X, double Y) Scene((double X, double Y) p) => (plane.A * p.X + plane.C * p.Y + plane.E, plane.B * p.X + plane.D * p.Y + plane.F);

    /// <summary>
    /// On which side of its outlines a figure lies: 1 for the right (y down), -1 for the left, as the largest of them turns. Its holes
    /// turn the other way (the counters of B, e and o).
    /// </summary>
    static int Turn(List<List<(double X, double Y)>> outlines) =>
        outlines.Count == 0 || Roof.Area(outlines.MaxBy(o => Math.Abs(Roof.Area(o)))!) >= 0 ? 1 : -1;

    /// <summary>The same in the scene, where a flipped shape turns the other way.</summary>
    int SceneTurn(List<List<(double X, double Y)>> outlines) => Turn(outlines) * (plane.A * plane.D < plane.B * plane.C ? -1 : 1);

    /// <summary>
    /// The closed outlines of the filled paths in the shape's pixels, simplified where they barely turn and grown by
    /// <paramref name="grow"/> pixels, into their holes too: a shape's line is part of its body, which reaches to the line's outer
    /// edge. An outline within another of its path is a hole there, whichever way it is drawn, and turns to the left.
    /// </summary>
    public static List<List<(double X, double Y)>> Outlines(EvaluatedGeometry geometry, double grow = 0)
    {
        var result = new List<List<(double X, double Y)>>();
        // The extrusion follows the paths that allow it (extrusionOk), filled or not: presets keep their shading and
        // decorations flat and extrude their outline path, and those without one (can, cube) stay flat (measured).
        foreach (var path in geometry.Paths.Where(p => p.ExtrusionOk))
        {
            var own = new List<List<(double X, double Y)>>();
            foreach (var (points, closed) in CompoundLines.Flatten(path.Segments))
            {
                if (!closed && path.Fill == "none")
                    continue;
                var outline = points.ToList();
                if (outline.Count > 1 && Distance(outline[0], outline[^1]) < 0.01)
                    outline.RemoveAt(outline.Count - 1);
                outline = Simplify(outline);
                if (outline.Count >= 3)
                    own.Add(outline);
            }
            foreach (var outline in own)
            {
                var hole = own.Count(o => o != outline && Roof.Contains(o, outline[0])) % 2 == 1;
                result.Add(Inset(Roof.Area(outline) < 0 == hole ? outline : [.. outline.AsEnumerable().Reverse()], -grow));
            }
        }
        return result;
    }

    /// <summary>Drops points where the outline turns by less than 4° and moves away from its way without them by less than 0.05 pixels.</summary>
    static List<(double X, double Y)> Simplify(List<(double X, double Y)> points)
    {
        if (points.Count < 8)
            return points;
        var kept = new List<(double X, double Y)> { points[0] };
        for (var i = 1; i < points.Count - 1; i++)
        {
            var (a, b, c) = (kept[^1], points[i], points[i + 1]);
            var angle1 = Math.Atan2(b.Y - a.Y, b.X - a.X);
            var angle2 = Math.Atan2(c.Y - b.Y, c.X - b.X);
            var turn = Math.Abs(Math.IEEERemainder(angle2 - angle1, 2 * Math.PI));
            if (turn > 4 * Math.PI / 180 || Math.Sin(turn) * Distance(a, b) * Distance(b, c) > 0.05 * Distance(a, c))
                kept.Add(b);
        }
        kept.Add(points[^1]);
        return kept;
    }

    /// <summary>
    /// The outline moved by <paramref name="distance"/> pixels to its right (y down), where its figure lies, or away from it when negative:
    /// every vertex along its corner's bisector so that both edges keep the distance (miters limited to four times the distance).
    /// </summary>
    static List<(double X, double Y)> Inset(List<(double X, double Y)> outline, double distance)
    {
        if (Math.Abs(distance) < 1e-9)
            return outline;
        var result = new List<(double X, double Y)>(outline.Count);
        for (var i = 0; i < outline.Count; i++)
        {
            var (prev, cur, next) = (outline[(i - 1 + outline.Count) % outline.Count], outline[i], outline[(i + 1) % outline.Count]);
            var n1 = Inward(prev, cur, 1);
            var n2 = Inward(cur, next, 1);
            var dot = 1 + n1.X * n2.X + n1.Y * n2.Y;
            var factor = distance * Math.Min(4, 2 / dot) / 2;
            result.Add(dot < 1e-6 ? (cur.X + n1.X * distance, cur.Y + n1.Y * distance) : (cur.X + (n1.X + n2.X) * factor, cur.Y + (n1.Y + n2.Y) * factor));
        }
        return result;
    }

    /// <summary>What a bevel <paramref name="distance"/> pixels wide leaves of a figure: the face inside it (see <see cref="Bevel"/>).</summary>
    public static List<List<(double X, double Y)>> Inside(List<List<(double X, double Y)>> outlines, double distance) =>
        distance < 0.01 ? outlines : new Roof(outlines, distance, Turn(outlines)).Rest;

    /// <summary>The line of a shape without a fill as a figure of its own, a frame: the outlines and, as holes, those <paramref name="width"/> pixels inside.</summary>
    public static List<List<(double X, double Y)>> Frame(List<List<(double X, double Y)>> outlines, double width) =>
        [.. outlines, .. Inside(outlines, width).Select(o => o.AsEnumerable().Reverse().ToList())];

    static (double X, double Y) Inward((double X, double Y) a, (double X, double Y) b, int sign)
    {
        var (dx, dy) = (b.X - a.X, b.Y - a.Y);
        var length = Math.Sqrt(dx * dx + dy * dy);
        // Clockwise outlines on screen (positive area with y down) have the inside on the right of travel.
        return length < 1e-9 ? (0, 0) : (-sign * dy / length, sign * dx / length);
    }

    (double X, double Y) Screen((double X, double Y, double Z) p)
    {
        var q = camera.Flatten(camera.Place(p));
        if (camera.TurnsPicture)
        {
            var (sin, cos) = Math.SinCos(rotation * Math.PI / 180);
            q = (q.X * cos - q.Y * sin, q.X * sin + q.Y * cos);
        }
        return (w / 2 + q.X, h / 2 + q.Y);
    }

    /// <summary>
    /// Adds a scene polygon with its normal, lit, if it faces the eye, or if it turns away and is seen from <paramref name="within"/>.
    /// Its <paramref name="colors"/> run from its first corner to its second, and with a normal for each of the two (a curved
    /// surface) the light does too.
    /// </summary>
    void Face(List<(double X, double Y, double Z)> polygon, (double X, double Y, double Z) normal, IReadOnlyList<(double At, RgbColor Color)> colors,
        ((double X, double Y, double Z) A, (double X, double Y, double Z) B)? smooth = null, List<Painted>? into = null, bool within = false)
    {
        var center = (X: polygon.Average(p => p.X), Y: polygon.Average(p => p.Y), Z: polygon.Average(p => p.Z));
        var view = camera.View(center);
        var towards = normal.X * view.X + normal.Y * view.Y + normal.Z * view.Z;
        if ((within ? -towards : towards) <= 1e-9)
            return;
        // Colors of one opacity make the piece translucent as a whole (see Painted), a material's and several go into its paint.
        var opacity = lighting.Opacity == null && colors.All(c => c.Color.A == colors[0].Color.A) ? colors[0].Color.A : 1;
        (string Color, double Opacity) Look(RgbColor color, (double X, double Y, double Z) n)
        {
            var own = OpacityOf(color, n, view, within);
            return (Lit(color, n, view, own, within), opacity < 1 ? 1 : own);
        }
        var (paint, share) = Look(colors[0].Color, normal);
        var translucent = share < 1;
        if (smooth != null || colors.Count > 1)
        {
            var looks = (colors.Count > 1 ? colors : [(0, colors[0].Color), (1, colors[0].Color)]).Select(c =>
                (c.At, Look: Look(c.Color, smooth is var (a, b) ? Normalize((a.X + (b.X - a.X) * c.At, a.Y + (b.Y - a.Y) * c.At, a.Z + (b.Z - a.Z) * c.At)) : normal))).ToList();
            if (looks.Exists(l => l.Look.Color != looks[0].Look.Color || Math.Abs(l.Look.Opacity - looks[0].Look.Opacity) > 0.004))
            {
                // Across the other two edges, along which nothing changes.
                var (from, to, end, start) = (Screen(polygon[0]), Screen(polygon[1]), Screen(polygon[2]), Screen(polygon[^1]));
                var along = (X: start.X - from.X + end.X - to.X, Y: start.Y - from.Y + end.Y - to.Y);
                var length = along.X * along.X + along.Y * along.Y;
                if (length > 1e-6)
                {
                    var across = ((to.X - from.X) * -along.Y + (to.Y - from.Y) * along.X) / length;
                    if (Math.Abs(across) > 1e-6)
                        to = (from.X - along.Y * across, from.Y + along.X * across);
                }
                var id = $"sg{++gradients}";
                defs.Append($"<linearGradient id=\"{id}\" gradientUnits=\"userSpaceOnUse\" x1=\"{Units.Css(from.X)}\" y1=\"{Units.Css(from.Y)}\" x2=\"{Units.Css(to.X)}\" y2=\"{Units.Css(to.Y)}\">");
                foreach (var (at, look) in looks)
                    defs.Append($"<stop offset=\"{Units.Css4(at)}\" stop-color=\"{look.Color}\"{(look.Opacity < 1 ? $" stop-opacity=\"{Units.Css4(look.Opacity)}\"" : "")}/>");
                defs.Append("</linearGradient>");
                translucent = looks.Exists(l => l.Look.Opacity < 1);
                // The gradient carries the opacity.
                (paint, share) = ($"url(#{id})", 1);
            }
        }
        var d = new StringBuilder();
        for (var i = 0; i < polygon.Count; i++)
        {
            var (x, y) = Screen(polygon[i]);
            d.Append(i == 0 ? 'M' : 'L').Append(Units.Css(x)).Append(' ').Append(Units.Css(y));
        }
        // A hairline in the face's color closes the seams between neighbouring faces; translucent faces go without (it
        // would show as a darker seam).
        var style = translucent
            ? $"fill=\"{paint}\"{(share < 1 ? $" opacity=\"{Units.Css4(share)}\"" : "")}"
            : $"fill=\"{paint}\" stroke=\"{paint}\" stroke-width=\"0.5\" stroke-linejoin=\"round\"";
        (into ?? faces).Add(new Painted(camera.Place(center).Z, style, $"{d}Z", opacity, within));
    }

    /// <summary>
    /// A color lit for a face with the given normal and opacity, as hex. On one seen from <paramref name="within"/> the light falls from
    /// outside and shows through, the highlights lie on its inner side (measured).
    /// </summary>
    string Lit(RgbColor color, (double X, double Y, double Z) normal, (double X, double Y, double Z) view, double opacity, bool within = false)
    {
        var shade = !within ? lighting.Shade(normal, view)
            : (lighting.Shade(normal, (-view.X, -view.Y, -view.Z)).Diffuse, lighting.Shade((-normal.X, -normal.Y, -normal.Z), view).Specular);
        return Lighting.Apply(color, Lighting.Through(shade, opacity)).ToHex();
    }

    /// <summary>The opacity of a face: that of its material, which counts alone (measured), or that of its color.</summary>
    double OpacityOf(RgbColor color, (double X, double Y, double Z) normal, (double X, double Y, double Z) view, bool within = false) =>
        lighting.Opacity == null ? color.A : lighting.OpacityAt(within ? (-normal.X, -normal.Y, -normal.Z) : normal, view);

    /// <summary>
    /// The extruded sides between z = <paramref name="front"/> and z = <paramref name="back"/>, in the colors the shape has along its
    /// outlines. Where something of the body lets them <paramref name="through"/>, those on the far side show too, from within.
    /// </summary>
    public void Extrusion(List<List<(double X, double Y)>> outlines, double front, double back, EdgeColors colors, bool through = false)
    {
        if (front - back < 0.01)
            return;
        var sign = SceneTurn(outlines);
        foreach (var local in outlines)
        {
            var outline = local.Select(Scene).ToList();
            var count = outline.Count;
            var normals = Enumerable.Range(0, count).Select(i => Inward(outline[i], outline[(i + 1) % count], sign)).Select(n => (X: -n.X, Y: -n.Y)).ToList();
            // Corners where the outline turns by less than 25° belong to a curve: their normal is the mean of both edges.
            (double X, double Y, double Z) Corner(int i, (double X, double Y) own)
            {
                var (before, after) = (normals[(i - 1 + count) % count], normals[i]);
                if (before.X * after.X + before.Y * after.Y < Math.Cos(25 * Math.PI / 180))
                    return (own.X, own.Y, 0);
                var (x, y) = (before.X + after.X, before.Y + after.Y);
                var length = Math.Sqrt(x * x + y * y);
                return length < 1e-9 ? (own.X, own.Y, 0) : (x / length, y / length, 0);
            }
            for (var i = 0; i < count; i++)
            {
                var (a, b) = (outline[i], outline[(i + 1) % count]);
                if (normals[i] == (0, 0) || colors(local[i], local[(i + 1) % count]) is not { } shown || shown.All(c => c.Color.A < 0.002))
                    continue;
                var (nx, ny) = normals[i];
                var startNormal = Corner(i, normals[i]);
                var endNormal = Corner((i + 1) % count, normals[i]);
                ((double X, double Y, double Z) A, (double X, double Y, double Z) B)? smooth = null;
                if (startNormal != (nx, ny, 0) || endNormal != (nx, ny, 0))
                    smooth = (startNormal, endNormal);
                List<(double X, double Y, double Z)> side = [(a.X, a.Y, front), (b.X, b.Y, front), (b.X, b.Y, back), (a.X, a.Y, back)];
                Face(side, (nx, ny, 0), shown, smooth);
                if (through)
                    Face(side, (nx, ny, 0), shown, smooth, within: true);
            }
        }
    }

    /// <summary>
    /// The sides where they draw out a picture (the element of this id in the shape's pixels): on each side the half pixel of it along
    /// the edge, stretched to the back, with the light over it.
    /// </summary>
    public void DrawnSides(List<List<(double X, double Y)>> outlines, double front, double back, string picture)
    {
        const double Strip = 0.5;
        foreach (var local in outlines)
        {
            for (var i = 0; i < local.Count; i++)
            {
                var (p, q) = (local[i], local[(i + 1) % local.Count]);
                var (a, b) = (Scene(p), Scene(q));
                var (outwards, into, length) = (Inward(a, b, -SceneTurn(outlines)), Inward(p, q, Turn(outlines)), Distance(p, q));
                (double X, double Y, double Z) normal = (outwards.X, outwards.Y, 0);
                var view = camera.View(((a.X + b.X) / 2, (a.Y + b.Y) / 2, (front + back) / 2));
                List<(double X, double Y)> side = [Screen((a.X, a.Y, front)), Screen((b.X, b.Y, front)), Screen((b.X, b.Y, back)), Screen((a.X, a.Y, back))];
                if (normal.X * view.X + normal.Y * view.Y <= 1e-9 || length < 1e-6 || Math.Abs(Roof.Area(side)) < 0.01)
                    continue;
                // Along the edge as the edge lies on the screen, across it from the front to the back; the strip begins half of it inside the
                // picture, whose rim is smoothed.
                var along = (X: (q.X - p.X) / length, Y: (q.Y - p.Y) / length);
                var (run, deep) = ((X: (side[1].X - side[0].X) / length, Y: (side[1].Y - side[0].Y) / length), (X: (side[3].X - side[0].X) / Strip, Y: (side[3].Y - side[0].Y) / Strip));
                var stretch = new Matrix(run.X * along.X + deep.X * into.X, run.Y * along.X + deep.Y * into.X, run.X * along.Y + deep.X * into.Y, run.Y * along.Y + deep.Y * into.Y, 0, 0);
                var start = stretch.Map((p.X + into.X * Strip / 2, p.Y + into.Y * Strip / 2));
                stretch = stretch with { E = side[0].X - start.X, F = side[0].Y - start.Y };
                if (Roof.Area(side) < 0)
                    side.Reverse();
                // A quarter of a pixel more all round closes the seams, as the lines round the other sides do.
                var d = new StringBuilder();
                foreach (var (x, y) in Inset(side, -0.25).Select(stretch.Invert().Map))
                    d.Append(d.Length == 0 ? 'M' : 'L').Append(Units.Css4(x)).Append(' ').Append(Units.Css4(y));
                var light = new Light(0);
                Overlay(light, normal, view, $"{d}Z", Share ?? 1);
                var clip = $"sg{++gradients}";
                defs.Append($"<clipPath id=\"{clip}\"><path d=\"{d}Z\"/></clipPath>");
                var drawing = $"<g style=\"isolation:isolate\"><use href=\"#{picture}\"/>{light.Markup()}</g>";
                faces.Add(new Painted(camera.Place(((a.X + b.X) / 2, (a.Y + b.Y) / 2, (front + back) / 2)).Z, "", "", Markup:
                    $"<g transform=\"matrix({Units.Css4(stretch.A)} {Units.Css4(stretch.B)} {Units.Css4(stretch.C)} {Units.Css4(stretch.D)} {Units.Css4(stretch.E)} {Units.Css4(stretch.F)})\">" +
                    $"<g clip-path=\"url(#{clip})\">{(Share == null ? drawing : $"<g mask=\"url(#{picture}m)\">{drawing}</g>")}</g></g>"));
            }
        }
    }

    /// <summary>
    /// The back face at z = <paramref name="z"/>: the fill's color, with the line's color on the outer band the line
    /// covers (the back shows the front's fill and line, measured).
    /// </summary>
    public void Back(List<List<(double X, double Y)>> outlines, double z, RgbColor color, RgbColor? line, double lineWidth)
    {
        if (line is { } lineColor && lineWidth > 0.01)
        {
            var inner = Inside(outlines, lineWidth);
            // A translucent back shows the line's band only (even-odd), not the fill over the line; the fill lies over
            // the band from wherever the back is seen (both sorted by the depth of the band's center, in thousandths of a pixel).
            var depth = Depth(outlines, z);
            Area(lighting.Opacity != null || color.A < 1 || lineColor.A < 1 ? [.. outlines, .. inner] : outlines, z, lineColor, depth);
            Area(inner, z, color, depth + 0.002);
        }
        else
        {
            Area(outlines, z, color, Depth(outlines, z));
        }
    }

    /// <summary>The depth of the center of outlines at z, as faces are sorted.</summary>
    double Depth(List<List<(double X, double Y)>> outlines, double z)
    {
        var points = outlines.SelectMany(o => o).Select(Scene).ToList();
        return points.Count == 0 ? 0 : camera.Place((points.Average(p => p.X), points.Average(p => p.Y), z)).Z;
    }

    /// <summary>
    /// The front face of an upright translucent body in its color: a piece like those of the bevel round it, so that it is made
    /// translucent with them as one picture and no seam shows between them.
    /// </summary>
    public void Front(List<List<(double X, double Y)>> outlines, RgbColor color)
    {
        var view = camera.View((0, 0, 0));
        var lit = Lit(color, (0, 0, 1), view, color.A);
        faces.Add(new Painted(Depth(outlines, 0), $"fill=\"{lit}\" fill-rule=\"evenodd\"", Projected(outlines, 0).Data, color.A));
    }

    /// <summary>A flat face looking backwards: all outlines at z, filled even-odd, sorted at <paramref name="depth"/>.</summary>
    void Area(List<List<(double X, double Y)>> outlines, double z, RgbColor color, double depth)
    {
        var points = outlines.SelectMany(o => o).Select(Scene).ToList();
        if (points.Count < 3)
            return;
        var center = (X: points.Average(p => p.X), Y: points.Average(p => p.Y), Z: z);
        var view = camera.View(center);
        if (-view.Z <= 1e-9)
            return;
        var opacity = OpacityOf(color, (0, 0, -1), view);
        var lit = Lit(color, (0, 0, -1), view, opacity);
        var d = new StringBuilder();
        foreach (var outline in outlines)
        {
            for (var i = 0; i < outline.Count; i++)
            {
                var p = Scene(outline[i]);
                var (x, y) = Screen((p.X, p.Y, z));
                d.Append(i == 0 ? 'M' : 'L').Append(Units.Css(x)).Append(' ').Append(Units.Css(y));
            }
            d.Append('Z');
        }
        var style = opacity < 1
            ? $"fill=\"{lit}\" fill-rule=\"evenodd\" opacity=\"{Units.Css4(opacity)}\""
            : $"fill=\"{lit}\" fill-rule=\"evenodd\" stroke=\"{lit}\" stroke-width=\"0.5\" stroke-linejoin=\"round\"";
        faces.Add(new Painted(depth, style, d.ToString()));
    }

    /// <summary>
    /// A bevel <paramref name="width"/> pixels wide from the outline inwards along the preset's profile, a <see cref="Roof"/> with
    /// bent sides. The top bevel rises <paramref name="height"/> pixels from the outline (behind) to its crest at z =
    /// <paramref name="z"/>, behind which some presets leave the front face lower (see <see cref="Sunk"/>); the bottom bevel falls as
    /// far from the outline at z to the back face. Where it is wider than half a stroke of the figure (a ring's, a glyph's), its sides
    /// meet in the middle, at the height the profile has there. The line, part of the body, colors the outer band of its width, a
    /// translucent one with the fill under its inner half (measured). Strips of one color are merged along the outline.
    /// </summary>
    /// <remarks>
    /// Without a color (pictures, gradients) the bevel shows the shape's own drawing, lit as a plain color is, channel by channel
    /// (measured under colored lights). Seen from the front the light is laid over the front face, which then must not be clipped
    /// (see <see cref="OverlayMarkup"/>); tilted, or where the drawing lets something through (see <see cref="Share"/>), it is laid
    /// on the bevel in bands (see <see cref="Bands"/>).
    /// </remarks>
    public void Bevel(List<List<(double X, double Y)>> outlines, double width, double height, double[] profile, RgbColor? color,
        double z = 0, bool bottom = false, RgbColor? line = null, double lineWidth = 0, RgbColor? tone = null)
    {
        if (width < 0.01 || height < 0.01)
            return;
        // Strips of half a pixel on small bevels and of a pixel on larger ones, as many as the profiles have steps at most.
        var size = Math.Max(width, height);
        var strips = Math.Clamp((int)Math.Ceiling(size * 2), 4, (int)Math.Clamp(size, 20, 60));
        // The strips, split where the line's band ends, at the crest of a profile that falls behind it and at both ends of a wall
        // (divot, cross), which would else be as wide as a strip.
        var ts = Enumerable.Range(0, strips + 1).Select(k => (double)k / strips).ToList();
        var lineEnd = line != null && color != null ? lineWidth / width : 0;
        var lineMiddle = line is { A: < 1 } ? lineEnd / 2 : lineEnd;
        var hides = !bottom && !camera.Flat && Sunk(height, profile) > 0.01;
        var crest = hides ? Array.FindLastIndex(profile, v => v > 0.999) / (profile.Length - 1.0) : 0;
        var walls = Enumerable.Range(0, profile.Length - 1).Where(i => Math.Abs(profile[i + 1] - profile[i]) > 0.3 && i > 0)
            .SelectMany(i => new[] { i / (profile.Length - 1.0), (i + 1) / (profile.Length - 1.0) });
        foreach (var split in walls.Append(lineEnd).Append(lineMiddle).Append(crest))
        {
            if (split > 1e-4 && split < 1 - 1e-4 && ts.All(t => Math.Abs(t - split) > 1e-4))
                ts.Add(split);
        }
        ts.Sort();
        double Rise(double t0, double t1) => height * (BevelProfiles.At(profile, t1) - BevelProfiles.At(profile, t0));
        // The depth of a band the drawing is laid on (see Bands).
        var bandDepth = Math.Max(1, height / 16);
        if (color == null && !camera.Flat)
        {
            // Steep strips are split into bands.
            ts = [.. ts.Zip(ts.Skip(1)).SelectMany(strip =>
            {
                var parts = Math.Max(1, (int)Math.Ceiling(Math.Abs(Rise(strip.First, strip.Second)) / bandDepth));
                return Enumerable.Range(0, parts).Select(i => strip.First + (strip.Second - strip.First) * i / parts);
            }), 1];
        }
        else
        {
            // Neighbours that rise alike are one strip.
            double Angle(double t0, double t1) => Math.Atan2(Rise(t0, t1), width * (t1 - t0));
            for (var k = ts.Count - 2; k > 0; k--)
            {
                if (Math.Abs(ts[k] - lineEnd) > 1e-4 && Math.Abs(ts[k] - lineMiddle) > 1e-4 && Math.Abs(ts[k] - crest) > 1e-4
                    && Math.Abs(Angle(ts[k - 1], ts[k]) - Angle(ts[k], ts[k + 1])) < 0.004)
                    ts.RemoveAt(k);
            }
        }
        if (camera.Flat && lighting.Opacity == null && (color != null || Share == null))
        {
            if (!bottom)
                Rings(outlines, width, height, profile, ts, color, tone, line, lineMiddle, lineEnd);
            return;
        }
        double Depth(double t) => bottom ? z - height * BevelProfiles.At(profile, t) : z - height * (1 - BevelProfiles.At(profile, t));
        var pieces = new List<Piece>();
        var roof = new Roof(outlines, width, Turn(outlines));
        for (var k = 0; k + 1 < ts.Count; k++)
        {
            var (t0, t1) = (ts[k], ts[k + 1]);
            var (z0, z1) = (Depth(t0), Depth(t1));
            var slope = (z1 - z0) / (width * (t1 - t0));
            var stripColor = t1 <= lineMiddle + 1e-9 ? line : t1 <= lineEnd + 1e-9 ? Over(line!.Value, color!.Value) : color;
            (double X, double Y, double Z) At(Roof.Corner corner, double inset)
            {
                var (x, y) = Scene(corner.At(inset));
                return (x, y, z0 + slope * (inset - width * t0));
            }
            // Which way a piece faces, outwards and towards the front (top) or the back (bottom), whether it is on the side turned to
            // the eye, where the bevel rises before the face, not behind it, and its light.
            ((double X, double Y, double Z) Normal, bool Near, string Light) Look(Roof.Side side)
            {
                var (x, y) = (plane.A * side.Inward.X + plane.C * side.Inward.Y, plane.B * side.Inward.X + plane.D * side.Inward.Y);
                var normal = bottom ? Normalize((x * slope, y * slope, -1)) : Normalize((-x * slope, -y * slope, 1));
                var view = camera.View(At(side.Left, side.From));
                var opacity = stripColor is { } own ? OpacityOf(own, normal, view) : 1;
                var ((r, g, b), (sr, sg, sb)) = lighting.Shade(normal, view);
                return (normal, x * view.X + y * view.Y < -1e-9, stripColor is { } c ? $"{Lit(c, normal, view, opacity)}/{opacity:F2}" : $"{r:F2} {g:F2} {b:F2}/{sr:F2} {sg:F2} {sb:F2}");
            }
            foreach (var (run, closed) in roof.Between(width * t0, width * t1))
            {
                // Neighbours with the same light become one polygon.
                var looks = run.ConvertAll(Look);
                for (int first = 0, end; first < run.Count; first = end)
                {
                    for (end = first + 1; end < run.Count && looks[end].Near == looks[first].Near && looks[end].Light == looks[first].Light;)
                        end++;
                    var (normal, near, _) = looks[first];
                    var (outer, inner) = (new List<(double X, double Y, double Z)> { At(run[first].Left, run[first].From) },
                        new List<(double X, double Y, double Z)> { At(run[first].Left, run[first].To) });
                    foreach (var side in run.GetRange(first, end - first))
                    {
                        outer.Add(At(side.Right, side.From));
                        inner.Add(At(side.Right, side.To));
                    }
                    if (stripColor is { } solid)
                        Face([.. outer, .. inner.AsEnumerable().Reverse()], normal, [(0, solid)], into: hides && near && t1 <= crest + 1e-9 ? rims : null);
                    else
                    {
                        // On the far side with a little of what comes before and after it along the outline: the near side is painted
                        // over it and closes the seam.
                        if (!near && end - first < run.Count)
                        {
                            if (closed || end < run.Count)
                            {
                                var after = run[end % run.Count];
                                outer.Add(Towards(outer[^1], At(after.Right, after.From)));
                                inner.Add(Towards(inner[^1], At(after.Right, after.To)));
                            }
                            if (closed || first > 0)
                            {
                                var before = run[(first + run.Count - 1) % run.Count];
                                outer.Insert(0, Towards(outer[0], At(before.Left, before.From)));
                                inner.Insert(0, Towards(inner[0], At(before.Left, before.To)));
                            }
                        }
                        pieces.Add(new Piece(k, near, outer, inner, normal));
                    }
                }
            }
        }
        // The drawing on the bevel: rings no deeper than a band together. On the far side the inner ones hide some of the outer ones,
        // on the near side the outer ones of the inner ones.
        foreach (var near in new[] { false, true })
        {
            Band? band = null;
            foreach (var ring in pieces.Where(p => p.Near == near).GroupBy(p => p.Ring).OrderBy(g => near ? -g.Key : g.Key))
            {
                var (t0, t1) = (ts[ring.Key], ts[ring.Key + 1]);
                var (low, high) = camera.Flat ? (0, 0) : (Math.Min(Depth(t0), Depth(t1)), Math.Max(Depth(t0), Depth(t1)));
                var before = near && hides && t1 <= crest + 1e-9;
                if (band == null || band.Before != before || Math.Max(band.High, high) - Math.Min(band.Low, low) > bandDepth * 1.01)
                    bands.Add(band = new Band(near != bottom, before) { Low = low, High = high });
                (band.Low, band.High) = (Math.Min(band.Low, low), Math.Max(band.High, high));
                band.Pieces.AddRange(ring);
            }
        }
    }

    /// <summary>
    /// A bevel seen straight from the front (see <see cref="Bevel"/>), cut into the strips between <paramref name="ts"/>: rings of half a pixel at least, each in
    /// the mean color of its strips, painted from the outline inwards. Every ring reaches half a pixel under the next one, its pieces a quarter under each other,
    /// so that no seams show and everything stands where it belongs: lines round the pieces, which close the seams of other bodies, would hide the narrow rings
    /// of a steep bevel under the light ones inside them, and make the body a quarter of a pixel larger all round (measured: PowerPoint's are exact).
    /// </summary>
    /// <param name="tone">The mean color of the drawing the light is laid over: where it takes it beyond white, the rest of the light is lost.</param>
    void Rings(List<List<(double X, double Y)>> outlines, double width, double height, double[] profile, List<double> ts, RgbColor? color, RgbColor? tone,
        RgbColor? line, double lineMiddle, double lineEnd)
    {
        const double Least = 0.5, Under = 0.5, Beside = 0.25;
        bool Parts(double t) => Math.Abs(t - lineMiddle) < 1e-9 || Math.Abs(t - lineEnd) < 1e-9;
        var rings = new List<List<(double From, double To)>>();
        foreach (var strip in ts.Zip(ts.Skip(1)))
        {
            if (rings.Count > 0 && !Parts(strip.First) && width * (strip.First - rings[^1][0].From) < Least - 1e-6)
                rings[^1].Add(strip);
            else
                rings.Add([strip]);
        }
        if (rings.Count > 1 && !Parts(rings[^1][0].From) && width * (1 - rings[^1][0].From) < Least - 1e-6)
        {
            rings[^2].AddRange(rings[^1]);
            rings.RemoveAt(rings.Count - 1);
        }
        double Depth(double inset) => height * (BevelProfiles.At(profile, Math.Min(inset / width, 1)) - 1);
        var face = lighting.Shade((0, 0, 1), camera.View((0, 0, 0)));
        var ground = this.Depth(outlines, 0);
        var roof = new Roof(outlines, width, Turn(outlines));
        for (var k = 0; k < rings.Count; k++)
        {
            var (t0, t1) = (rings[k][0].From, rings[k][^1].To);
            var ringColor = t1 <= lineMiddle + 1e-9 ? line : t1 <= lineEnd + 1e-9 ? Over(line!.Value, color!.Value) : color;
            (double X, double Y) On((double X, double Y) local, double inset)
            {
                var (x, y) = Scene(local);
                return Screen((x, y, Depth(inset)));
            }
            // The mean light of the strips: on a color that color, else what the drawing is taken times and what is added to it, past the front face's own.
            (RgbColor Times, RgbColor Plus, string Name) Look(Roof.Side side)
            {
                var (x, y) = (plane.A * side.Inward.X + plane.C * side.Inward.Y, plane.B * side.Inward.X + plane.D * side.Inward.Y);
                var (px, py) = Scene(side.Left.At(side.From));
                var view = camera.View((px, py, Depth(side.From)));
                var (times, plus) = (new RgbColor(0, 0, 0), new RgbColor(0, 0, 0));
                foreach (var (from, to) in rings[k])
                {
                    var slope = height * (BevelProfiles.At(profile, to) - BevelProfiles.At(profile, from)) / (width * (to - from));
                    var shade = lighting.Shade(Normalize((-x * slope, -y * slope, 1)), view);
                    var share = (to - from) / (t1 - t0);
                    if (ringColor is { } own)
                    {
                        var lit = Lighting.Apply(own, shade);
                        times = new RgbColor(times.R + lit.R * share, times.G + lit.G * share, times.B + lit.B * share);
                        continue;
                    }
                    var ((r, g, b), (sr, sg, sb)) = Beyond(shade, face);
                    (r, sr) = Shown(r, sr, tone?.R);
                    (g, sg) = Shown(g, sg, tone?.G);
                    (b, sb) = Shown(b, sb, tone?.B);
                    (times, plus) = (new RgbColor(times.R + r * share, times.G + g * share, times.B + b * share), new RgbColor(plus.R + sr * share, plus.G + sg * share, plus.B + sb * share));
                }
                return (times, plus, ringColor != null ? times.ToHex() : FormattableString.Invariant($"{times.R:F2} {times.G:F2} {times.B:F2}/{plus.R:F2} {plus.G:F2} {plus.B:F2}"));

                static (double Times, double Plus) Shown(double times, double plus, double? tone) =>
                    tone is not { } own || own * times + plus <= 1 ? (times, plus) : own * times < 1 ? (times, 1 - own * times) : (1 / own, 0);
            }
            // How far inwards a side is painted: on under the next ring, and under the front face where that is painted over it; where it ends in the middle
            // of a stroke a little over the side across from it.
            double Deep(Roof.Side side) => side.To < width * t1 - 1e-6 ? side.To + Beside : k + 1 < rings.Count || color != null ? side.To + Under : side.To;
            foreach (var (run, closed) in roof.Between(width * t0, width * t1))
            {
                var looks = run.ConvertAll(Look);
                for (int first = 0, end; first < run.Count; first = end)
                {
                    for (end = first + 1; end < run.Count && looks[end].Name == looks[first].Name;)
                        end++;
                    var (outer, inner) = (new List<(double X, double Y)>(), new List<(double X, double Y)>());
                    void Add(Roof.Corner corner, Roof.Side side, double way)
                    {
                        // Past the end of the piece it goes on along the edge beyond its corner, past its inner side straight inwards: where the
                        // corner itself went on, a sharp one would run far across the figure.
                        var along = way > 0 ? corner.Right.Along : corner.Left.Along;
                        var deep = Deep(side);
                        (double X, double Y) Past((double X, double Y) p, double more) =>
                            (p.X + along.X * way * Beside + side.Inward.X * more, p.Y + along.Y * way * Beside + side.Inward.Y * more);
                        outer.Add(On(Past(corner.At(side.From), 0), side.From));
                        inner.Add(On(Past(corner.At(side.To), deep - side.To), deep));
                    }
                    var whole = closed && end - first == run.Count;
                    Add(run[first].Left, run[first], whole ? 0 : -1);
                    for (var i = first; i < end; i++)
                        Add(run[i].Right, run[i], whole || i < end - 1 ? 0 : 1);
                    inner.Reverse();
                    var d = new StringBuilder();
                    foreach (var (x, y) in outer.Concat(inner))
                        d.Append(d.Length == 0 ? 'M' : 'L').Append(Units.Css(x)).Append(' ').Append(Units.Css(y));
                    d.Append('Z');
                    var (times, plus, _) = looks[first];
                    if (ringColor is { } own)
                        faces.Add(new Painted(ground - 0.001 * (rings.Count - k), $"fill=\"{times.ToHex()}\"", d.ToString(), own.A));
                    else
                        shading.Add((times.R, times.G, times.B), (plus.R, plus.G, plus.B), d.ToString(), k);
                }
            }
        }
    }

    /// <summary>How far the front face lies behind the crest of a bevel <paramref name="height"/> pixels high.</summary>
    public static double Sunk(double height, double[] profile) => height * (1 - profile[^1]);

    /// <summary>A piece of a bevel that shows the shape's drawing: points along the outer side of its ring and those across from them.</summary>
    sealed record Piece(int Ring, bool Near, List<(double X, double Y, double Z)> Outer, List<(double X, double Y, double Z)> Inner,
        (double X, double Y, double Z) Normal);

    /// <summary>The point half a pixel from one towards another, or the other where it is nearer.</summary>
    static (double X, double Y, double Z) Towards((double X, double Y, double Z) from, (double X, double Y, double Z) to)
    {
        var length = Math.Sqrt(Math.Pow(to.X - from.X, 2) + Math.Pow(to.Y - from.Y, 2));
        return length < 0.5 ? to : (from.X + (to.X - from.X) / length / 2, from.Y + (to.Y - from.Y) / length / 2, from.Z);
    }

    /// <summary>
    /// Pieces of about one depth on the side turned to the eye or the other; those <paramref name="before"/> the face hide some of it.
    /// </summary>
    sealed class Band(bool low, bool before)
    {
        public bool Before { get; } = before;

        /// <summary>
        /// The depth the drawing lies at, the least on the near side of a top bevel and on the far one of a bottom bevel: seen from the
        /// eye every point of the band lies over the drawing there, none beside it.
        /// </summary>
        public double Z => low ? Low : High;
        public double Low { get; set; }
        public double High { get; set; }
        public List<Piece> Pieces { get; } = [];
    }

    readonly List<Band> bands = [];

    /// <summary>The mean opacity of the shape's drawing where it lets something through, null where it does not.</summary>
    public double? Share { get; init; }

    (double Z, string Shown, string Light)? sheet;

    /// <summary>
    /// The back at z = <paramref name="z"/> where it shows the shape's own drawing (measured: gradients and pictures, mirrored as seen
    /// through the body, lit as a back is).
    /// </summary>
    public void DrawnBack(List<List<(double X, double Y)>> outlines, double z)
    {
        var (light, path) = (new Light(1), PathData(outlines));
        Overlay(light, (0, 0, -1), camera.View((0, 0, z)), path, Share ?? 1);
        sheet = (z, path, light.Markup());
    }

    /// <summary>
    /// The bevels of a body with a drawing of its own, and its back, in the order they are painted: for each band the depth at
    /// which the drawing lies on it, what of the drawing shows (path data) and the light on it (SVG), both in the shape's pixels;
    /// those <paramref name="before"/> the front face, or those to be painted ahead of it.
    /// </summary>
    public IEnumerable<(double Z, string Shown, string Light)> Bands(bool before)
    {
        var local = plane.Invert();
        // A little more under the band painted next closes the seam between them, half a pixel where nothing shows through.
        var more = Share == null ? 0.5 : 0.1;
        foreach (var band in bands.Where(b => b.Before == before))
        {
            var z = band.Z;
            var shown = new StringBuilder();
            var light = new Light(1);
            foreach (var piece in band.Pieces)
            {
                var points = piece.Outer.Concat(piece.Inner).ToList();
                var view = camera.View((points.Average(p => p.X), points.Average(p => p.Y), points.Average(p => p.Z)));
                if (piece.Normal.X * view.X + piece.Normal.Y * view.Y + piece.Normal.Z * view.Z <= 1e-9)
                    continue;
                (double X, double Y, double Z) Beyond((double X, double Y, double Z) p, (double X, double Y, double Z) from)
                {
                    var length = Math.Sqrt(Math.Pow(p.X - from.X, 2) + Math.Pow(p.Y - from.Y, 2));
                    return length < 1e-9 ? p : (p.X + (p.X - from.X) / length * more, p.Y + (p.Y - from.Y) / length * more, p.Z);
                }
                var outer = piece.Near && piece.Ring > 0 ? piece.Outer.Zip(piece.Inner, Beyond) : piece.Outer;
                var inner = piece.Near ? piece.Inner : piece.Inner.Zip(piece.Outer, Beyond);
                shown.Append(On(outer.Concat(inner.Reverse())));
                Overlay(light, piece.Normal, view, On(piece.Outer.Concat(piece.Inner.AsEnumerable().Reverse())), Share ?? 1);
            }

            // Where the eye sees the points in the plane the drawing lies in.
            string On(IEnumerable<(double X, double Y, double Z)> points) => Path(points.Select(p =>
            {
                var v = camera.View(p);
                var way = (z - p.Z) / v.Z;
                return local.Map((p.X + v.X * way, p.Y + v.Y * way));
            }));
            if (shown.Length > 0)
                yield return (z, shown.ToString(), light.Markup());
        }
        if (!before && sheet is { } back)
            yield return back;
    }

    /// <summary>
    /// The contour (a:sp3d/@contourW): a tube of the given width around the body's rims and its edges along the extrusion (creases
    /// and, on curved sides, the silhouette), in a <paramref name="color"/> no light changes. The tube shows half its width outside
    /// an edge; inside, a face coming towards the eye from the edge at an angle α to the screen covers all but r·cos α of it
    /// (measured: a circle bevel leaves only the outer half, a face seen from the side a sliver). The rims lie at z =
    /// <paramref name="front"/> and <paramref name="back"/>; the <paramref name="top"/> bevel rises from the front rim, the
    /// <paramref name="bottom"/> one falls from the back rim. The rim turned to the eye lies over everything, the others among the
    /// body's faces, whose nearer ones hide them: of a rim whose bevel turns away from the eye what reaches beyond the bevel shows
    /// (measured). Where these let something <paramref name="through"/>, all rims and edges show.
    /// </summary>
    public void Contour(List<List<(double X, double Y)>> outlines, double front, double back, double width, RgbColor color,
        (double Width, double Height, double[] Profile) top, (double Width, double Height, double[] Profile) bottom, bool through = false)
    {
        var r = width / 2;
        if (r < 0.01)
            return;
        contourColor = color;
        // How steeply a bevel leaves the outline: its rise per pixel inwards over the first strip.
        static double Rise((double Width, double Height, double[] Profile) bevel) => bevel.Width < 0.01 || bevel.Height < 0.01 ? 0
            : bevel.Height * (BevelProfiles.At(bevel.Profile, 0.05) - BevelProfiles.At(bevel.Profile, 0)) / (bevel.Width * 0.05);
        var (frontRise, backRise) = (Rise(top), Rise(bottom));
        var deep = front - back > 0.01;
        var sign = SceneTurn(outlines);
        foreach (var local in outlines)
        {
            var outline = local.Select(Scene).ToList();
            var count = outline.Count;
            var inward = Enumerable.Range(0, count).Select(i => Inward(outline[i], outline[(i + 1) % count], sign)).ToList();
            (double X, double Y, double Z) At(int i, double z) => (outline[i].X, outline[i].Y, z);
            (double X, double Y, double Z) Middle(int i, double z) => ((outline[i].X + outline[(i + 1) % count].X) / 2, (outline[i].Y + outline[(i + 1) % count].Y) / 2, z);
            bool Faces((double X, double Y, double Z) normal, (double X, double Y, double Z) at)
            {
                var v = camera.View(at);
                return normal.X * v.X + normal.Y * v.Y + normal.Z * v.Z > 1e-9;
            }
            var walls = Enumerable.Range(0, count).Select(i => deep && inward[i] != (0, 0) && Faces((-inward[i].X, -inward[i].Y, 0), Middle(i, (front + back) / 2))).ToList();
            // Whether the outline turns by 25° or more at the start of a segment.
            var creases = Enumerable.Range(0, count).Select(i =>
            {
                var before = inward[(i - 1 + count) % count];
                return before == (0, 0) || inward[i] == (0, 0) || before.X * inward[i].X + before.Y * inward[i].Y < Math.Cos(25 * Math.PI / 180);
            }).ToList();
            // An edge lies just before the side it borders, a curved one as a whole.
            var depths = Enumerable.Range(0, count).Select(i => camera.Place(Middle(i, (front + back) / 2)).Z + 0.002).ToList();
            var start = Math.Max(0, creases.IndexOf(true));
            for (int step = 0, length; step < count; step += length)
            {
                for (length = 1; step + length < count && !creases[(start + step + length) % count];)
                    length++;
                var side = Enumerable.Range(start + step, length).Select(k => k % count).ToList();
                var nearest = side.Max(k => walls[k] ? depths[k] : double.MinValue);
                foreach (var k in side)
                    depths[k] = Math.Max(depths[k], nearest);
            }
            var facing = Faces((0, 0, 1), (0, 0, front));
            // Where the outline turns into the body, how far across a segment the bevel on the other side of the notch reaches over it.
            var notches = Enumerable.Range(0, count).Select(i =>
            {
                var (p, q, before) = (outline[i], outline[(i + 1) % count], inward[(i - 1 + count) % count]);
                return before.X * (q.X - p.X) + before.Y * (q.Y - p.Y) < 0;
            }).ToList();
            double Beyond(int i)
            {
                var (bevel, z, away) = facing ? (top, front, 1) : (bottom, back, -1);
                var (from, to, rim) = (Screen(At(i, z)), Screen(At((i + 1) % count, z)), Screen(Middle(i, z)));
                var length = Distance(from, to);
                if (length < 1e-6 || bevel.Width < 0.01)
                    return 0;
                var (x, y, _) = Middle(i, z);
                var inner = Screen((x + inward[i].X, y + inward[i].Y, z));
                var outwards = (X: (to.Y - from.Y) / length, Y: (from.X - to.X) / length);
                if (outwards.X * (inner.X - rim.X) + outwards.Y * (inner.Y - rim.Y) > 0)
                    outwards = (-outwards.X, -outwards.Y);
                return Enumerable.Range(0, 21).Max(k =>
                {
                    var t = k / 20.0;
                    var at = Screen((x + inward[i].X * bevel.Width * t, y + inward[i].Y * bevel.Width * t, z + away * bevel.Height * BevelProfiles.At(bevel.Profile, t)));
                    return (at.X - rim.X) * outwards.X + (at.Y - rim.Y) * outwards.Y;
                });
            }
            (double X, double Y, double Z) Surface(int i, double rise) => Normalize((inward[i].X, inward[i].Y, rise));
            (double X, double Y, double Z) SurfaceNormal(int i, double rise) => Normalize((-inward[i].X * rise, -inward[i].Y * rise, 1));

            // The front rim: between the front (face or top bevel) and the sides, or the back when nothing is extruded.
            var frontSides = new List<(double X, double Y, double Z)[]>();
            var frontShown = new List<bool>();
            for (var i = 0; i < count; i++)
            {
                var face = Surface(i, frontRise);
                var other = deep ? (0, 0, -1) : Surface(i, -backRise);
                frontSides.Add([face, other]);
                // A flat shape shows its face from both sides.
                var flat = !deep && frontRise == 0 && backRise == 0;
                var backNormal = Normalize((-inward[i].X * backRise, -inward[i].Y * backRise, -1));
                frontShown.Add(inward[i] != (0, 0) && (flat || walls[i] || Faces(SurfaceNormal(i, frontRise), Middle(i, front)) || !deep && Faces(backNormal, Middle(i, front))));
            }
            Rim(Enumerable.Range(0, count).Select(i => At(i, front)).ToList(), frontSides, frontShown, notches, Beyond, r, facing || !deep ? null : depths);
            if (!deep)
                continue;

            // The back rim: between the sides and the back (face or bottom bevel).
            var backSides = new List<(double X, double Y, double Z)[]>();
            var backShown = new List<bool>();
            for (var i = 0; i < count; i++)
            {
                backSides.Add([(0, 0, 1), Surface(i, -backRise)]);
                var backNormal = Normalize((-inward[i].X * backRise, -inward[i].Y * backRise, -1));
                backShown.Add(inward[i] != (0, 0) && (through || walls[i] || Faces(backNormal, Middle(i, back))));
            }
            Rim(Enumerable.Range(0, count).Select(i => At(i, back)).ToList(), backSides, backShown, notches, Beyond, r, facing ? depths : null);

            // Along the extrusion: creases where the outline turns by 25° or more (drawn when a side beside them shows),
            // the silhouette where a curved side turns away.
            for (var i = 0; i < count; i++)
            {
                var previous = (i - 1 + count) % count;
                if (inward[i] == (0, 0) || inward[previous] == (0, 0))
                    continue;
                if (creases[i] ? !(through || walls[previous] || walls[i]) : walls[previous] == walls[i])
                    continue;
                var p = outline[i];
                var (before, after) = (outline[previous], outline[(i + 1) % count]);
                (double X, double Y, double Z) Along((double X, double Y) q) => Normalize((q.X - p.X, q.Y - p.Y, 0));
                var depth = Math.Max(walls[previous] ? depths[previous] : double.MinValue, walls[i] ? depths[i] : double.MinValue);
                Tube([(p.X, p.Y, front), (p.X, p.Y, back)], [[Along(before), Along(after)]], closed: false, r, [depth]);
            }
        }
    }

    /// <summary>
    /// The legacyWireframe material: every edge of the body's mesh as a line, hidden ones included (the rims and a
    /// line along the extrusion at every corner of the outline, measured), in PowerPoint in the shape's line color and
    /// width, just outside the body (see SlideRenderer; measured: LibreOffice's Scene3d_material_wireframe, a 1 pt
    /// black outline draws 1.33 px wide wires), in Word as black hairlines on its edges.
    /// </summary>
    public void Wireframe(List<List<(double X, double Y)>> outlines, double front, double back, RgbColor? color = null, double width = 0)
    {
        (wireColor, wireWidth) = (color ?? RgbColor.Black, width > 0 ? width : 0.75);
        var deep = front - back > 0.01;
        foreach (var local in outlines)
        {
            var outline = local.Select(Scene).ToList();
            foreach (var z in deep ? new[] { front, back } : [front])
            {
                for (var i = 0; i < outline.Count; i++)
                {
                    var (x, y) = Screen((outline[i].X, outline[i].Y, z));
                    wires.Append(i == 0 ? 'M' : 'L').Append(Units.Css(x)).Append(' ').Append(Units.Css(y));
                }
                wires.Append('Z');
            }
            if (!deep)
                continue;
            foreach (var p in outline)
            {
                var (a, b) = (Screen((p.X, p.Y, front)), Screen((p.X, p.Y, back)));
                wires.Append('M').Append(Units.Css(a.X)).Append(' ').Append(Units.Css(a.Y)).Append('L').Append(Units.Css(b.X)).Append(' ').Append(Units.Css(b.Y));
            }
        }
    }

    readonly StringBuilder wires = new();
    RgbColor wireColor = RgbColor.Black;
    double wireWidth = 0.75;

    /// <summary>
    /// The tube along a rim: the runs of segments that show, closed when all of them do, as far as the bevel <paramref name="beyond"/>
    /// a notch leaves them. The other runs of the rim nearest to the eye lie behind the bevel, each at its own depth.
    /// </summary>
    void Rim(List<(double X, double Y, double Z)> points, List<(double X, double Y, double Z)[]> sides, List<bool> shown, List<bool> notches, Func<int, double> beyond,
        double r, List<double>? depths)
    {
        var count = points.Count;
        if (shown.All(s => s))
        {
            Tube(points, sides, closed: true, r, depths);
            return;
        }
        var first = shown.FindIndex(s => !s);
        if (shown.Contains(true))
        {
            while (!shown[first])
                first = (first + 1) % count;
        }
        for (int step = 0, length; step < count; step += length)
        {
            var start = (first + step) % count;
            for (length = 1; step + length < count && shown[(start + length) % count] == shown[start];)
                length++;
            var run = Enumerable.Range(start, length).Select(k => k % count).ToList();
            var end = (start + length) % count;
            List<(double X, double Y, double Z)> line = [.. run.Select(k => points[k]), points[end]];
            if (shown[start])
                Tube(line, run.ConvertAll(k => sides[k]), closed: false, r, depths == null ? null : run.ConvertAll(k => depths[k]),
                    startsBehind: notches[start] ? beyond((start + count - 1) % count) : null, endsBehind: notches[end] ? beyond(end) : null);
            else if (depths == null)
                Tube(line, run.ConvertAll(_ => Array.Empty<(double X, double Y, double Z)>()), closed: false, r,
                    Enumerable.Range(0, length).Select(k => camera.Place(((line[k].X + line[k + 1].X) / 2, (line[k].Y + line[k + 1].Y) / 2, line[k].Z)).Z).ToList());
        }
    }

    /// <summary>
    /// The visible band of a tube of radius <paramref name="r"/> along a polyline of the scene, with the faces beside each segment
    /// (directions from the edge into them). Every segment is a tube of its own whose ends are half octagons turned with it (measured:
    /// a corner of one cuts that of a square, two of them show at the tip of a triangle, and in the notches of a flat star the band is
    /// as round on the face). Over everything, or at the <paramref name="depths"/> of its segments among the body's faces. An open end
    /// may lie behind something that hides so many pixels of it.
    /// </summary>
    void Tube(List<(double X, double Y, double Z)> points, List<(double X, double Y, double Z)[]> sides, bool closed, double r, List<double>? depths,
        double? startsBehind = null, double? endsBehind = null)
    {
        var segments = closed ? points.Count : points.Count - 1;
        var screen = points.Select(Screen).ToList();
        static (double X, double Y) Shortened((double X, double Y) end, (double X, double Y) other, double by) =>
            Distance(end, other) is var length && length <= by ? other : (end.X + (other.X - end.X) * by / length, end.Y + (other.Y - end.Y) * by / length);
        if (startsBehind is { } hidden)
            screen[0] = Shortened(screen[0], screen[1], hidden);
        if (endsBehind is { } covered)
            screen[^1] = Shortened(screen[^1], screen[^2], covered);
        var radius = points.Select(p => r * camera.Scale(camera.Place(p))).ToList();
        var normals = new (double X, double Y)[segments];
        var widths = new (double Plus, double Minus)[segments];
        for (var k = 0; k < segments; k++)
        {
            var (a, b) = (screen[k], screen[(k + 1) % points.Count]);
            var length = Distance(a, b);
            if (length < 1e-6)
                continue;
            var n = (X: -(b.Y - a.Y) / length, Y: (b.X - a.X) / length);
            normals[k] = n;
            var (pa, pb) = (points[k], points[(k + 1) % points.Count]);
            var middle = ((pa.X + pb.X) / 2, (pa.Y + pb.Y) / 2, (pa.Z + pb.Z) / 2);
            var view = Normalize(camera.View(middle));
            var m = Screen(middle);
            var scale = camera.Scale(camera.Place(middle));
            var (plus, minus) = (1.0, 1.0);
            foreach (var u in sides[k])
            {
                if (u.X * view.X + u.Y * view.Y + u.Z * view.Z <= 1e-9)
                    continue;
                // The face comes towards the eye: it covers the tube beyond r times its share across the edge.
                var q = Screen((middle.Item1 + u.X, middle.Item2 + u.Y, middle.Item3 + u.Z));
                var across = ((q.X - m.X) * n.X + (q.Y - m.Y) * n.Y) / scale;
                if (across >= 0)
                    plus = Math.Min(plus, across);
                else
                    minus = Math.Min(minus, -across);
            }
            widths[k] = (plus, minus);
        }
        const double Eighth = Math.PI / 4;
        // How far a segment turns from the one before it, positive towards its normal; a quarter to both sides at an open end.
        (double Plus, double Minus) Turn(int before, int after, bool atEnd)
        {
            if ((before < 0 ? startsBehind : after >= segments ? endsBehind : null) != null)
                return (0, 0);
            if (before < 0 || after >= segments || normals[before] == (0, 0) || normals[after] == (0, 0))
                return (Math.PI / 2, Math.PI / 2);
            var (n, m) = (normals[before], normals[after]);
            var angle = Math.Atan2(n.X * m.Y - n.Y * m.X, n.X * m.X + n.Y * m.Y);
            // The octagons only cover the outer side of the turn; one of the two is enough where they have no corner there.
            var size = Math.Abs(angle);
            if (size * r < 0.05 || !atEnd && size <= Eighth)
                return (0, 0);
            return angle < 0 ? (size, 0) : (0, size);
        }
        // Points round the end of a tube from its side towards its axis, as far as the angle.
        static List<(double X, double Y)> Round((double X, double Y) center, double radius, (double X, double Y) side, (double X, double Y) axis, double angle)
        {
            (double X, double Y) At(double a, double share) =>
                (center.X + (side.X * Math.Cos(a) + axis.X * Math.Sin(a)) * radius * share, center.Y + (side.Y * Math.Cos(a) + axis.Y * Math.Sin(a)) * radius * share);
            var round = new List<(double X, double Y)> { At(0, 1) };
            if (angle <= 0)
                return round;
            var corner = Eighth;
            for (; corner < angle - 1e-6; corner += Eighth)
                round.Add(At(corner, 1));
            round.Add(At(angle, angle <= Eighth ? 1 : Math.Cos(Eighth / 2) / Math.Cos(corner - angle - Eighth / 2)));
            round.Add(center);
            return round;
        }
        for (var k = 0; k < segments; k++)
        {
            var n = normals[k];
            if (n == (0, 0))
                continue;
            var (ia, ib) = (k, (k + 1) % points.Count);
            var (a, b) = (screen[ia], screen[ib]);
            var (plus, minus) = widths[k];
            var (against, axis, ahead) = ((X: -n.X, Y: -n.Y), (X: n.Y, Y: -n.X), (X: -n.Y, Y: n.X));
            var start = Turn(closed ? (k - 1 + segments) % segments : k - 1, k, atEnd: false);
            var end = Turn(k, closed ? (k + 1) % segments : k + 1, atEnd: true);
            var corners = new List<(double X, double Y)>();
            corners.AddRange(Round(a, radius[ia] * plus, n, ahead, start.Plus).AsEnumerable().Reverse());
            corners.AddRange(Round(b, radius[ib] * plus, n, axis, end.Plus));
            corners.AddRange(Round(b, radius[ib] * minus, against, axis, end.Minus).AsEnumerable().Reverse());
            corners.AddRange(Round(a, radius[ia] * minus, against, ahead, start.Minus));
            // One orientation for all pieces, so that their union fills with the nonzero rule.
            var area = Roof.Area(corners);
            if (Math.Abs(area) < 1e-9)
                continue;
            if (area < 0)
                corners.Reverse();
            var d = new StringBuilder();
            foreach (var (x, y) in corners)
                d.Append(d.Length == 0 ? 'M' : 'L').Append(Units.Css(x)).Append(' ').Append(Units.Css(y));
            d.Append('Z');
            // The pieces of a translucent contour are one, or they would show where they overlap.
            if (depths != null && contourColor.A >= 1)
                faces.Add(new Painted(depths[k], $"fill=\"{contourColor.ToHex()}\"", d.ToString()));
            else
                contour.Append(d);
        }
    }

    /// <summary>What lies before the front face: the near side of a bevel up to its crest, where the face is lower.</summary>
    readonly List<Painted> rims = [];

    /// <summary>The light on a bevel seen from the front, over the unclipped front face (see <see cref="Rings"/>).</summary>
    readonly Light shading = new(0);

    /// <summary>
    /// Light laid over a drawing by blending, m times the drawing plus p, in the modes browsers, pictures and PDF files all know
    /// (adding is not one of a PDF's): the drawing times m / (1 - p), up to one and then beyond, screened with p; where p is
    /// below zero, the drawing burnt by -p / m and then times m + p. Each step is a picture of its own, in which a line in the
    /// color of its pieces, half of its <paramref name="width"/> beyond them, closes the seams between them; without one the pieces are
    /// painted ring by ring, each over those before it.
    /// </summary>
    sealed class Light(double width)
    {
        static readonly string[] Modes = ["color-burn", "multiply", "color-dodge", "screen"];
        readonly SortedDictionary<(int Mode, int Ring, string Color), StringBuilder> parts = [];
        readonly bool[] begun = new bool[Modes.Length];

        public void Add((double R, double G, double B) times, (double R, double G, double B) plus, string path, int ring = 0)
        {
            const double Least = 0.004;
            static double Burn(double m, double p) => p < 0 ? 1 + p / Math.Max(m, Least) : 1;
            static double Times(double m, double p) => p < 0 ? m + p : m / Math.Max(1 - p, Least);
            static double More(double m, double p) => Times(m, p) is > 1 and var beyond ? 1 - 1 / beyond : 0;
            Put(0, Burn(times.R, plus.R), Burn(times.G, plus.G), Burn(times.B, plus.B));
            Put(1, Times(times.R, plus.R), Times(times.G, plus.G), Times(times.B, plus.B));
            Put(2, More(times.R, plus.R), More(times.G, plus.G), More(times.B, plus.B));
            Put(3, plus.R, plus.G, plus.B);

            void Put(int mode, double r, double g, double b)
            {
                var color = new RgbColor(Math.Clamp(r, 0, 1), Math.Clamp(g, 0, 1), Math.Clamp(b, 0, 1)).ToHex();
                // What changes nothing is painted only over what reaches under it.
                if (color == (mode < 2 ? RgbColor.White : RgbColor.Black).ToHex() && (width > 0 || !begun[mode]))
                    return;
                begun[mode] = true;
                if (!parts.TryGetValue((mode, ring, color), out var data))
                    parts[(mode, ring, color)] = data = new StringBuilder();
                data.Append(path);
            }
        }

        public string Markup() => string.Concat(parts.GroupBy(p => p.Key.Mode).Select(mode =>
            $"<g style=\"mix-blend-mode:{Modes[mode.Key]}\"{(width > 0 ? $" stroke-width=\"{Units.Css(width)}\" stroke-linejoin=\"round\"" : "")}>" +
            string.Concat(mode.Select(p => $"<path d=\"{p.Value}\" fill=\"{p.Key.Color}\"{(width > 0 ? $" stroke=\"{p.Key.Color}\"" : "")}/>")) + "</g>"));
    }

    /// <summary>
    /// Adds the light on a piece with this normal, seen from here, on <paramref name="path"/>: for a drawing without light, of this mean
    /// opacity.
    /// </summary>
    void Overlay(Light light, (double X, double Y, double Z) normal, (double X, double Y, double Z) view, string path, double opacity = 1)
    {
        var (diffuse, specular) = Lighting.Through(lighting.Shade(normal, view), opacity);
        light.Add(diffuse, specular, path);
    }

    /// <summary>What a light does to a drawing that is lit by another one already: what it is taken times, and what is added to it.</summary>
    static ((double R, double G, double B) Times, (double R, double G, double B) Plus) Beyond(
        ((double R, double G, double B) Diffuse, (double R, double G, double B) Specular) light, ((double R, double G, double B) Diffuse, (double R, double G, double B) Specular) own)
    {
        static double Times(double here, double there) => here / Math.Max(there, 0.02);
        var (diffuse, specular) = light;
        diffuse = (Times(diffuse.R, own.Diffuse.R), Times(diffuse.G, own.Diffuse.G), Times(diffuse.B, own.Diffuse.B));
        return (diffuse, (specular.R - own.Specular.R * diffuse.R, specular.G - own.Specular.G * diffuse.G, specular.B - own.Specular.B * diffuse.B));
    }

    /// <summary>A color laid over another.</summary>
    static RgbColor Over(RgbColor top, RgbColor below)
    {
        var alpha = top.A + below.A * (1 - top.A);
        double Mixed(double t, double b) => alpha < 1e-9 ? 0 : (t * top.A + b * below.A * (1 - top.A)) / alpha;
        return new(Mixed(top.R, below.R), Mixed(top.G, below.G), Mixed(top.B, below.B), alpha);
    }

    /// <summary>The closed path through points, to a tenth of a pixel.</summary>
    static string Path(IEnumerable<(double X, double Y)> points)
    {
        var d = new StringBuilder();
        foreach (var (x, y) in points)
            d.Append(d.Length == 0 ? 'M' : 'L').Append(Units.Css(Math.Round(x, 1))).Append(' ').Append(Units.Css(Math.Round(y, 1)));
        return d.Append('Z').ToString();
    }

    /// <summary>
    /// The number of the gradient a paint names, 0 for a color. The gradients are numbered through all that is drawn: by their names as
    /// texts pieces as far away as each other would lie in another order wherever the numbers get a digit more.
    /// </summary>
    static int Gradient(string style)
    {
        const string name = "url(#sg";
        var at = style.IndexOf(name, StringComparison.Ordinal);
        if (at < 0)
            return 0;
        var number = style.AsSpan(at + name.Length);
        return int.TryParse(number[..Math.Max(0, number.IndexOf(')'))], NumberStyles.None, CultureInfo.InvariantCulture, out var found) ? found : 0;
    }

    /// <summary>
    /// Pieces from the farthest to the nearest, those behind each other in one paint as a single path. The translucent ones of one
    /// picture (see <see cref="Painted"/>) lie where the farthest of them does, those seen from within behind everything.
    /// </summary>
    static string MergePaths(List<Painted> list)
    {
        if (list.Count == 0)
            return "";
        var ordered = list.OrderBy(f => f.Within ? 0 : 1).ThenBy(f => Math.Round(f.Depth, 3)).ThenBy(f => Gradient(f.Style)).ThenBy(f => f.Style, StringComparer.Ordinal).ToList();
        var sb = new StringBuilder(ordered.Count * 48);
        void Merge(List<Painted> pieces)
        {
            for (int i = 0, j; i < pieces.Count; i = j)
            {
                if (pieces[i].Markup is { } own)
                {
                    sb.Append(own);
                    j = i + 1;
                    continue;
                }
                sb.Append("<path d=\"");
                for (j = i; j < pieces.Count && pieces[j].Style == pieces[i].Style; j++)
                    sb.Append(pieces[j].Path);
                sb.Append("\" ").Append(pieces[i].Style).Append("/>");
            }
        }
        while (ordered.Count > 0)
        {
            var first = ordered[0];
            var end = first.Opacity < 1 ? 0 : ordered.FindIndex(f => f.Opacity < 1) is var next and >= 0 ? next : ordered.Count;
            if (end > 0)
            {
                Merge(ordered.GetRange(0, end));
                ordered.RemoveRange(0, end);
                continue;
            }
            bool Alike(Painted f) => f.Opacity == first.Opacity && f.Within == first.Within;
            sb.Append($"<g opacity=\"{Units.Css4(first.Opacity)}\">");
            Merge(ordered.FindAll(Alike));
            sb.Append("</g>");
            ordered.RemoveAll(Alike);
        }
        return sb.ToString();
    }

    /// <summary>The shading drawn over a textured front face, farthest first, and the contour over everything.</summary>
    public string OverlayMarkup()
    {
        return shading.Markup() + MergePaths(rims) +
            (contour.Length > 0 ? $"<path d=\"{contour}\" fill=\"{contourColor.ToHex()}\"{(contourColor.A < 1 ? $" fill-opacity=\"{Units.Css4(contourColor.A)}\"" : "")}/>" : "") +
            (wires.Length > 0 ? $"<path d=\"{wires}\" fill=\"none\" stroke=\"{wireColor.ToHex()}\"{(wireColor.A < 1 ? $" stroke-opacity=\"{Units.Css4(wireColor.A)}\"" : "")}" +
                $" stroke-width=\"{Units.Css(wireWidth)}\" stroke-linejoin=\"round\"/>" : "");
    }

    /// <summary>The faces collected so far as SVG, farthest first.</summary>
    public string Markup() => (defs.Length > 0 ? $"<defs>{defs}</defs>" : "") + MergePaths(faces);

    /// <summary>The outlines at z = <paramref name="z"/> on the screen as path data, with the box they cover.</summary>
    public (string Data, (double X, double Y, double W, double H) Bounds) Projected(List<List<(double X, double Y)>> outlines, double z)
    {
        var d = new StringBuilder();
        var (minX, minY, maxX, maxY) = (double.MaxValue, double.MaxValue, double.MinValue, double.MinValue);
        foreach (var local in outlines)
        {
            for (var i = 0; i < local.Count; i++)
            {
                var p = Scene(local[i]);
                var (x, y) = Screen((p.X, p.Y, z));
                (minX, minY, maxX, maxY) = (Math.Min(minX, x), Math.Min(minY, y), Math.Max(maxX, x), Math.Max(maxY, y));
                d.Append(i == 0 ? 'M' : 'L').Append(Units.Css(x)).Append(' ').Append(Units.Css(y));
            }
            d.Append('Z');
        }
        return d.Length == 0 ? ("", (0, 0, 0, 0)) : (d.ToString(), (minX, minY, maxX - minX, maxY - minY));
    }

    /// <summary>SVG path data of outlines (shape pixels).</summary>
    public static string PathData(IEnumerable<List<(double X, double Y)>> outlines)
    {
        var d = new StringBuilder();
        foreach (var outline in outlines)
        {
            for (var i = 0; i < outline.Count; i++)
                d.Append(i == 0 ? 'M' : 'L').Append(Units.Css(outline[i].X)).Append(' ').Append(Units.Css(outline[i].Y));
            d.Append('Z');
        }
        return d.ToString();
    }

    static (double X, double Y, double Z) Normalize((double X, double Y, double Z) v)
    {
        var length = Math.Sqrt(v.X * v.X + v.Y * v.Y + v.Z * v.Z);
        return (v.X / length, v.Y / length, v.Z / length);
    }

    static double Distance((double X, double Y) a, (double X, double Y) b) => Math.Sqrt((a.X - b.X) * (a.X - b.X) + (a.Y - b.Y) * (a.Y - b.Y));
}
