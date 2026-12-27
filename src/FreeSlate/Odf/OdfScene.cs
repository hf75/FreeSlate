using System.Globalization;
using System.Numerics;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>
/// A scene in three dimensions (dr3d:scene) as a picture and as a model that can be turned: its cubes, spheres, extruded
/// and turned outlines, seen by the camera and lit by the lights the scene says. What bodies are covered with besides a
/// color (pictures, gradients) is their mean color, and edges are not rounded.
/// </summary>
sealed partial class OdfScene
{
    /// <summary>What a body is made of.</summary>
    sealed record Matter(Vector3 Color, float Opacity, Vector3 Shine, float Shininess, Vector3 Glow, Vector3? Edge, double EdgeWidth);

    /// <summary>A flat face within its outlines, or a piece of a round one with a direction at each corner.</summary>
    sealed record Face(Vector3[][] Outlines, Vector3[]? Normals, Matter Matter, bool Edged);

    readonly List<Face> faces = [];
    readonly XElement scene;
    readonly Func<XElement, OdfLook> lookOf;
    readonly OdfPaint paint;

    OdfScene(XElement scene, Func<XElement, OdfLook> lookOf, OdfPaint paint) => (this.scene, this.lookOf, this.paint) = (scene, lookOf, paint);

    /// <summary>The picture of a scene that takes a room of this size (points); null where nothing can be seen.</summary>
    /// <param name="lookOf">The look of a shape.</param>
    public static byte[]? Picture(XElement scene, double width, double height, Func<XElement, OdfLook> lookOf, OdfPaint paint)
    {
        if (width < 0.5 || height < 0.5)
            return null;
        var drawn = new OdfScene(scene, lookOf, paint);
        drawn.Gather(scene, Matrix4x4.Identity, 0);
        return drawn.faces.Count == 0 ? null : drawn.Draw(width, height);
    }

    void Gather(XElement group, Matrix4x4 around, int depth)
    {
        foreach (var body in group.Elements())
        {
            if (body.Name.Namespace != OdfNs.Dr3d || depth > 16)
                continue;
            var matrix = Transform((string?)body.Attribute(OdfNs.Dr3d + "transform")) * around;
            if (body.Name.LocalName == "scene")
            {
                Gather(body, matrix, depth + 1);
                continue;
            }
            if (body.Name.LocalName is not ("cube" or "sphere" or "extrude" or "rotate"))
                continue;
            var look = lookOf(body);
            if (Made(look) is not { } matter)
                continue;
            var from = faces.Count;
            switch (body.Name.LocalName)
            {
                case "cube":
                    Cube(Point(body, "min-edge", new(-2500)), Point(body, "max-edge", new(2500)), matter);
                    break;
                case "sphere":
                    Sphere(Point(body, "center", default), Point(body, "size", new(5000)), Segments(look, "horizontal"), Segments(look, "vertical"), matter);
                    break;
                case "extrude":
                    Extruded(Outlines(body), Length(look[OdfNs.Dr3d + "depth"], 1000), (float)Math.Clamp(OdfUnits.Percent(look[OdfNs.Dr3d + "back-scale"]) ?? 1, 0, 10),
                        look[OdfNs.Dr3d + "close-front"] != "false", look[OdfNs.Dr3d + "close-back"] != "false", matter);
                    break;
                default:
                    Turned(Outlines(body), Segments(look, "horizontal"), OdfUnits.Degrees(look[OdfNs.Dr3d + "end-angle"]) is { } end && end != 0 ? Math.Clamp(end, -360, 360) : 360, matter);
                    break;
            }
            for (var i = from; i < faces.Count; i++)
            {
                var face = faces[i];
                faces[i] = face with
                {
                    Outlines = [.. face.Outlines.Select(o => o.Select(p => Vector3.Transform(p, matrix)).ToArray())],
                    Normals = face.Normals?.Select(n => Vector3.Normalize(Vector3.TransformNormal(n, matrix))).ToArray(),
                };
            }
            if (faces.Count > 400_000)
                return;
        }
    }

    Matter? Made(OdfLook look)
    {
        static Vector3? Rgb(string? text) => OdfUnits.Color(text) is { } c ? new Vector3(Hex(c, 0), Hex(c, 2), Hex(c, 4)) : null;
        static float Hex(string c, int at) => int.Parse(c.AsSpan(at, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture) / 255f;
        var fill = paint.Fill(look, 100, 100, "solid");
        var edge = look[OdfNs.Draw + "stroke"] is { } stroke && stroke != "none" ? Rgb(look[OdfNs.Svg + "stroke-color"]) ?? Vector3.Zero : (Vector3?)null;
        if (fill == null || fill.Name.LocalName == "noFill" && edge == null)
            return null;
        var colors = fill.Descendants().Where(e => e.Name.LocalName == "srgbClr").Select(e => Rgb("#" + (string?)e.Attribute("val")) ?? Vector3.One).ToList();
        var color = colors.Count == 0 ? Rgb(look[OdfNs.Draw + "fill-color"]) ?? new Vector3(0.45f, 0.62f, 0.81f) : colors.Aggregate(Vector3.Zero, (a, b) => a + b) / colors.Count;
        return new(color, fill.Name.LocalName == "noFill" ? 0 : (float)Math.Clamp(OdfUnits.Percent(look[OdfNs.Draw + "opacity"]) ?? 1, 0, 1), Rgb(look[OdfNs.Dr3d + "specular-color"]) ?? Vector3.One,
            (float)Math.Clamp((OdfUnits.Percent(look[OdfNs.Dr3d + "shininess"]) ?? 0.15) * 100, 1, 128), Rgb(look[OdfNs.Dr3d + "emissive-color"]) ?? Vector3.Zero, edge, OdfUnits.Points(look[OdfNs.Svg + "stroke-width"]) ?? 0);
    }

    static int Segments(OdfLook look, string way) => (int)Math.Clamp(OdfUnits.Number(look[OdfNs.Dr3d + (way + "-segments")]) ?? 24, 3, 250);

    /// <summary>A length in the unit of a scene, a hundredth of a millimeter.</summary>
    static float Length(string? text, double otherwise) =>
        text == null ? (float)otherwise : (float)(text.Length > 0 && char.IsLetter(text[^1]) ? (OdfUnits.Points(text) ?? 0) * 2540 / 72 : OdfUnits.Number(text) ?? otherwise);

    static Vector3 Point(XElement of, string name, Vector3 otherwise)
    {
        var parts = ((string?)of.Attribute(OdfNs.Dr3d + name))?.Trim('(', ')', ' ').Split((char[])[' ', ',', '\t', '\n', '\r'], StringSplitOptions.RemoveEmptyEntries);
        return parts is { Length: >= 3 } ? new(Length(parts[0], 0), Length(parts[1], 0), Length(parts[2], 0)) : otherwise;
    }

    [GeneratedRegex(@"(\w+)\s*\(([^)]*)\)")]
    private static partial Regex Function();

    static Matrix4x4 Transform(string? text)
    {
        var result = Matrix4x4.Identity;
        foreach (Match one in Function().Matches(text ?? ""))
        {
            var said = one.Groups[2].Value.Split((char[])[' ', ',', '\t', '\n', '\r'], StringSplitOptions.RemoveEmptyEntries);
            float At(int i, double otherwise = 0) => i < said.Length ? Length(said[i], otherwise) : (float)otherwise;
            float Angle() => (float)((said.Length > 0 ? OdfUnits.Degrees(said[0]) ?? 0 : 0) * Math.PI / 180);
            result *= one.Groups[1].Value.ToLowerInvariant() switch
            {
                "matrix" when said.Length >= 12 => new Matrix4x4(At(0), At(1), At(2), 0, At(3), At(4), At(5), 0, At(6), At(7), At(8), 0, At(9), At(10), At(11), 1),
                "translate" => Matrix4x4.CreateTranslation(At(0), At(1), At(2)),
                "scale" => Matrix4x4.CreateScale(At(0, 1), At(1, 1), At(2, 1)),
                "rotatex" => Matrix4x4.CreateRotationX(Angle()),
                "rotatey" => Matrix4x4.CreateRotationY(Angle()),
                "rotatez" => Matrix4x4.CreateRotationZ(Angle()),
                _ => Matrix4x4.Identity,
            };
        }
        return result;
    }

    void Cube(Vector3 a, Vector3 b, Matter matter)
    {
        Vector3 At(int i) => new((i & 1) == 0 ? a.X : b.X, (i & 2) == 0 ? a.Y : b.Y, (i & 4) == 0 ? a.Z : b.Z);
        foreach (int[] side in (int[][])[[0, 1, 3, 2], [4, 5, 7, 6], [0, 1, 5, 4], [2, 3, 7, 6], [0, 2, 6, 4], [1, 3, 7, 5]])
            faces.Add(new([[.. side.Select(At)]], null, matter, true));
    }

    void Sphere(Vector3 center, Vector3 size, int across, int down, Matter matter)
    {
        Vector3 Way(int i, int j)
        {
            var (a, b) = (2 * Math.PI * i / across, Math.PI * j / down);
            return new((float)(Math.Sin(b) * Math.Cos(a)), (float)Math.Cos(b), (float)(Math.Sin(b) * Math.Sin(a)));
        }
        for (var i = 0; i < across; i++)
        {
            for (var j = 0; j < down; j++)
            {
                Vector3[] ways = [Way(i, j), Way(i + 1, j), Way(i + 1, j + 1), Way(i, j + 1)];
                Quad([.. ways.Select(w => center + w * size / 2)], [.. ways.Select(w => Vector3.Normalize(w / size))], matter);
            }
        }
    }

    void Quad(Vector3[] corners, Vector3[] normals, Matter matter)
    {
        faces.Add(new([[corners[0], corners[1], corners[2]]], [normals[0], normals[1], normals[2]], matter, false));
        faces.Add(new([[corners[0], corners[2], corners[3]]], [normals[0], normals[2], normals[3]], matter, false));
    }

    /// <summary>The outlines of a body's path as points, whose second numbers go up as the scene's do (a cone's top is at 5000, its foot at -5000); whether each is closed.</summary>
    static List<(Vector2[] Points, bool Closed)> Outlines(XElement body)
    {
        var result = new List<(Vector2[], bool)>();
        var (points, closed) = (new List<Vector2>(), false);
        void End()
        {
            if (points.Count > 1)
                result.Add((points.Count > 2 && closed && Vector2.Distance(points[0], points[^1]) < 0.01f ? [.. points.SkipLast(1)] : [.. points], closed));
            (points, closed) = ([], false);
        }
        foreach (var (step, at) in OdfPath.Svg((string?)body.Attribute(OdfNs.Svg + "d") ?? "").Parts.SelectMany(p => p.Steps))
        {
            switch (step)
            {
                case OdfPath.Step.Move:
                    End();
                    points.Add(new((float)at[0], (float)at[1]));
                    break;
                case OdfPath.Step.Line:
                    points.Add(new((float)at[0], (float)at[1]));
                    break;
                case OdfPath.Step.Curve when points.Count > 0:
                    var (from, one, two, to) = (points[^1], new Vector2((float)at[0], (float)at[1]), new Vector2((float)at[2], (float)at[3]), new Vector2((float)at[4], (float)at[5]));
                    for (var i = 1; i <= 12; i++)
                    {
                        var t = i / 12f;
                        points.Add((1 - t) * (1 - t) * (1 - t) * from + 3 * t * (1 - t) * (1 - t) * one + 3 * t * t * (1 - t) * two + t * t * t * to);
                    }
                    break;
                case OdfPath.Step.Close:
                    closed = true;
                    break;
            }
        }
        End();
        return result;
    }

    /// <summary>The directions of an outline's sides at both ends of each piece: the same at corners that are nearly straight.</summary>
    static (Vector2 From, Vector2 To)[] Sides(Vector2[] outline, bool closed)
    {
        var count = closed ? outline.Length : outline.Length - 1;
        var plain = Enumerable.Range(0, count).Select(i => outline[(i + 1) % outline.Length] - outline[i]).Select(d => d.LengthSquared() < 1e-9f ? Vector2.UnitX : Vector2.Normalize(new(d.Y, -d.X))).ToArray();
        Vector2 Joined(int i, int j) => (closed || j >= 0 && j < count) && Vector2.Dot(plain[i], plain[(j + count) % count]) > 0.85f ? Vector2.Normalize(plain[i] + plain[(j + count) % count]) : plain[i];
        return [.. Enumerable.Range(0, count).Select(i => (Joined(i, i - 1), Joined(i, i + 1)))];
    }

    void Extruded(List<(Vector2[] Points, bool Closed)> outlines, float depth, float scale, bool front, bool back, Matter matter)
    {
        if (outlines.Count == 0)
            return;
        var all = outlines.SelectMany(o => o.Points).ToList();
        var middle = new Vector2((all.Min(p => p.X) + all.Max(p => p.X)) / 2, (all.Min(p => p.Y) + all.Max(p => p.Y)) / 2);
        Vector3 Behind(Vector2 p) => new(middle + (p - middle) * scale, 0);
        Vector3 Before(Vector2 p) => new(p, depth);
        var filled = outlines.Where(o => o.Closed && o.Points.Length > 2).ToList();
        if (filled.Count > 0 && front)
            faces.Add(new([.. filled.Select(o => o.Points.Select(Before).ToArray())], null, matter, true));
        if (filled.Count > 0 && back)
            faces.Add(new([.. filled.Select(o => o.Points.Select(Behind).ToArray())], null, matter, true));
        foreach (var (points, closed) in outlines)
        {
            var sides = Sides(points, closed);
            for (var i = 0; i < points.Length && matter.Edge != null; i++)
            {
                // Its lines: along both ends, and from one to the other at each corner.
                if (i < sides.Length && !(closed && front && back))
                {
                    faces.Add(new([[Before(points[i]), Before(points[(i + 1) % points.Length])]], null, matter, true));
                    faces.Add(new([[Behind(points[i]), Behind(points[(i + 1) % points.Length])]], null, matter, true));
                }
                if (depth != 0 && (!closed && (i == 0 || i == sides.Length) || Vector2.Dot(sides[(i + sides.Length - 1) % sides.Length].To, sides[i % sides.Length].From) < 0.99f))
                    faces.Add(new([[Before(points[i]), Behind(points[i])]], null, matter, true));
            }
            for (var i = 0; i < sides.Length; i++)
            {
                var (a, b) = (points[i], points[(i + 1) % points.Length]);
                var (from, to) = (new Vector3(sides[i].From, 0), new Vector3(sides[i].To, 0));
                Quad([Before(a), Before(b), Behind(b), Behind(a)], [from, to, to, from], matter);
            }
        }
    }

    void Turned(List<(Vector2[] Points, bool Closed)> outlines, int around, double end, Matter matter)
    {
        Vector3 At(Vector2 p, int i)
        {
            var angle = end * Math.PI / 180 * i / around;
            return new((float)(p.X * Math.Cos(angle)), p.Y, (float)(-p.X * Math.Sin(angle)));
        }
        foreach (var (points, closed) in outlines)
        {
            var sides = Sides(points, closed);
            for (var i = 0; i < sides.Length; i++)
            {
                var (a, b) = (points[i], points[(i + 1) % points.Length]);
                for (var j = 0; j < around; j++)
                    Quad([At(a, j), At(b, j), At(b, j + 1), At(a, j + 1)], [At(sides[i].From, j), At(sides[i].To, j), At(sides[i].To, j + 1), At(sides[i].From, j + 1)], matter);
            }
        }
        if (Math.Abs(end) < 359.9 && outlines.Where(o => o.Closed && o.Points.Length > 2).ToList() is { Count: > 0 } filled)
        {
            faces.Add(new([.. filled.Select(o => o.Points.Select(p => At(p, 0)).ToArray())], null, matter, true));
            faces.Add(new([.. filled.Select(o => o.Points.Select(p => At(p, around)).ToArray())], null, matter, true));
        }
    }

    /// <summary>What the scene's camera sees: which way each thing lies from it, and the box round all bodies, which fills the scene's room.</summary>
    /// <param name="Way">A direction as the camera has it: across, up and toward it.</param>
    /// <param name="Seen">A place as the camera has it.</param>
    /// <param name="Own">What turns the directions of the scene's bodies.</param>
    /// <param name="Far">Whether what is far away is smaller.</param>
    /// <param name="Box">The box in the picture: where it begins and how large it is, down the picture.</param>
    sealed record Sight(Func<Vector3, Vector3> Way, Func<Vector3, Vector3> Seen, Matrix4x4 Own, bool Far, (float Left, float Top, float Wide, float Tall) Box)
    {
        /// <summary>Across, down and how near: the last linear over the picture in both ways of looking.</summary>
        public Vector3 Flat(Vector3 seen) => Far ? new(seen.X / -seen.Z, seen.Y / seen.Z, 1 / -seen.Z) : new(seen.X, -seen.Y, seen.Z);
    }

    Sight? Looked()
    {
        // The camera: where it stands, what way is to it and what way is up.
        var eye = Point(scene, "vrp", new(0, 0, 10000));
        var toward = Point(scene, "vpn", Vector3.UnitZ);
        toward = toward.LengthSquared() < 1e-9f ? Vector3.UnitZ : Vector3.Normalize(toward);
        var right = Vector3.Cross(Point(scene, "vup", Vector3.UnitY), toward);
        right = right.LengthSquared() < 1e-9f ? Vector3.UnitX : Vector3.Normalize(right);
        var up = Vector3.Cross(toward, right);
        var own = Transform((string?)scene.Attribute(OdfNs.Dr3d + "transform"));
        Vector3 Way(Vector3 v) => new(Vector3.Dot(v, right), Vector3.Dot(v, up), Vector3.Dot(v, toward));
        Vector3 Seen(Vector3 p) => Way(Vector3.Transform(p, own) - eye);

        // The box round all bodies fills the scene's room.
        var points = faces.SelectMany(f => f.Outlines).SelectMany(o => o).ToList();
        var (low, high) = (points.Aggregate(Vector3.Min), points.Aggregate(Vector3.Max));
        var corners = Enumerable.Range(0, 8).Select(i => Seen(new((i & 1) == 0 ? low.X : high.X, (i & 2) == 0 ? low.Y : high.Y, (i & 4) == 0 ? low.Z : high.Z))).ToList();
        var sight = new Sight(Way, Seen, own, (string?)scene.Attribute(OdfNs.Dr3d + "projection") != "parallel" && corners.All(c => c.Z < -1), default);
        var flat = corners.Select(sight.Flat).ToList();
        var (left, top) = (flat.Min(c => c.X), flat.Min(c => c.Y));
        var (wide, tall) = (flat.Max(c => c.X) - left, flat.Max(c => c.Y) - top);
        return wide <= 0 || tall <= 0 || !float.IsFinite(wide) || !float.IsFinite(tall) ? null : sight with { Box = (left, top, wide, tall) };
    }

    /// <summary>The light a body throws to the viewer that looks this way, as the camera has it.</summary>
    Func<Matter, Vector3, Vector3> Lit()
    {
        var lights = Lights();
        var ambient = OdfUnits.Color((string?)scene.Attribute(OdfNs.Dr3d + "ambient-color")) is { } said ? Light(said) : new Vector3(0.4f);
        return (matter, way) =>
        {
            var color = matter.Glow + matter.Color * ambient;
            foreach (var (direction, light, shines) in lights)
            {
                var straight = Vector3.Dot(way, direction);
                if (straight <= 0)
                    continue;
                color += matter.Color * light * straight;
                // The light a glossy body throws to the viewer.
                if (shines && 2 * straight * way.Z - direction.Z is > 0 and var gleam)
                    color += matter.Shine * MathF.Pow(gleam, matter.Shininess);
            }
            return Vector3.Clamp(color, Vector3.Zero, Vector3.One);
        };
    }

    /// <summary>The faces as the camera sees them, those in front over those behind, in a picture with nothing around them.</summary>
    byte[]? Draw(double width, double height)
    {
        if (Looked() is not { } sight)
            return null;
        var (far, own) = (sight.Far, sight.Own);
        var (left, top, wide, tall) = sight.Box;
        const int Fine = 3;
        var scale = Math.Min(3, 1600 / Math.Max(width, height));
        var (columns, rows) = (Math.Max(1, (int)Math.Round(width * scale)), Math.Max(1, (int)Math.Round(height * scale)));
        var (w, h) = (columns * Fine, rows * Fine);
        Vector3 Placed(Vector3 seen) => sight.Flat(seen) is var f ? new((f.X - left) / wide * w, (f.Y - top) / tall * h, f.Z) : default;
        var near = new float[w * h];
        Array.Fill(near, float.NegativeInfinity);
        var colors = new Vector4[w * h];
        var lit = Lit();

        foreach (var solid in (bool[])[true, false])
        {
            foreach (var face in faces.Where(f => f.Matter.Opacity >= 0.999f == solid))
                Paint(face);
        }
        return Metafiles.Png.Encode(columns, rows, Shrunk());

        void Paint(Face face)
        {
            var seen = face.Outlines.Select(o => o.Select(sight.Seen).ToArray()).ToArray();
            var placed = seen.Select(o => o.Select(Placed).ToArray()).ToArray();
            var normal = Normal(seen);
            if (face.Matter.Opacity > 0)
            {
                // Three points that say how near each place of the face is, and which way it looks there.
                var (a, b, c) = Three(placed);
                var area = (b.X - a.X) * (c.Y - a.Y) - (c.X - a.X) * (b.Y - a.Y);
                if (Math.Abs(area) > 1e-6f)
                {
                    var directions = face.Normals?.Select(n => sight.Way(Vector3.TransformNormal(n, own))).ToArray();
                    var center = seen[0].Aggregate(Vector3.Zero, (x, y) => x + y) / seen[0].Length;
                    Fill(placed, (x, y, at) =>
                    {
                        var s = ((x - a.X) * (c.Y - a.Y) - (c.X - a.X) * (y - a.Y)) / area;
                        var t = ((b.X - a.X) * (y - a.Y) - (x - a.X) * (b.Y - a.Y)) / area;
                        var depth = a.Z + s * (b.Z - a.Z) + t * (c.Z - a.Z);
                        if (depth < near[at])
                            return;
                        var way = directions == null ? normal : Vector3.Normalize(directions[0] + s * (directions[1] - directions[0]) + t * (directions[2] - directions[0]));
                        // Faces are lit on the side one sees.
                        if (Vector3.Dot(normal, far ? -center : Vector3.UnitZ) < 0 && directions == null || directions != null && way.Z < 0 && Vector3.Dot(way, far ? -center : Vector3.UnitZ) < 0)
                            way = -way;
                        Put(at, depth, new(lit(face.Matter, way), 1), face.Matter.Opacity);
                    });
                }
            }
            if (face.Matter.Edge is { } edge && face.Edged)
            {
                foreach (var outline in placed)
                {
                    for (var i = 0; i < (outline.Length > 2 ? outline.Length : 1); i++)
                        Line(outline[i], outline[(i + 1) % outline.Length], new(edge, 1), Math.Max(Fine, face.Matter.EdgeWidth * scale * Fine));
                }
            }
        }

        void Put(int at, float depth, Vector4 color, float opacity)
        {
            if (opacity >= 0.999f)
                (near[at], colors[at]) = (depth, color);
            else
            {
                var below = colors[at];
                var whole = opacity + below.W * (1 - opacity);
                colors[at] = new Vector4((new Vector3(color.X, color.Y, color.Z) * opacity + new Vector3(below.X, below.Y, below.Z) * below.W * (1 - opacity)) / whole, whole);
            }
        }

        // Each point of the picture within an odd number of the outlines.
        void Fill(Vector3[][] outlines, Action<float, float, int> paint)
        {
            var (from, to) = (Math.Max(0, (int)Math.Floor(outlines.Min(o => o.Min(p => p.Y)) - 0.5f)), Math.Min(h - 1, (int)Math.Ceiling(outlines.Max(o => o.Max(p => p.Y)))));
            var crossings = new List<float>();
            for (var row = from; row <= to; row++)
            {
                var y = row + 0.5f;
                crossings.Clear();
                foreach (var outline in outlines)
                {
                    for (var i = 0; i < outline.Length; i++)
                    {
                        var (p, q) = (outline[i], outline[i + 1 < outline.Length ? i + 1 : 0]);
                        if (p.Y <= y != q.Y <= y)
                            crossings.Add(p.X + (y - p.Y) / (q.Y - p.Y) * (q.X - p.X));
                    }
                }
                crossings.Sort();
                for (var i = 0; i + 1 < crossings.Count; i += 2)
                {
                    for (var x = Math.Max(0, (int)Math.Ceiling(crossings[i] - 0.5f)); x < w && x + 0.5f < crossings[i + 1]; x++)
                        paint(x + 0.5f, y, row * w + x);
                }
            }
        }

        void Line(Vector3 a, Vector3 b, Vector4 color, double thick)
        {
            var along = new Vector2(b.X - a.X, b.Y - a.Y);
            if (along.Length() < 1e-3f)
                return;
            var aside = Vector2.Normalize(new(-along.Y, along.X)) * (float)thick / 2;
            var (over, length) = (Math.Abs(a.Z) * 1e-3f, along.LengthSquared());
            Fill([[new(a.X + aside.X, a.Y + aside.Y, 0), new(b.X + aside.X, b.Y + aside.Y, 0), new(b.X - aside.X, b.Y - aside.Y, 0), new(a.X - aside.X, a.Y - aside.Y, 0)]], (x, y, at) =>
            {
                var depth = a.Z + Math.Clamp(((x - a.X) * along.X + (y - a.Y) * along.Y) / length, 0, 1) * (b.Z - a.Z);
                if (depth + over >= near[at])
                    Put(at, depth, color, 1);
            });
        }

        byte[] Shrunk()
        {
            var pixels = new byte[columns * rows * 4];
            for (var i = 0; i < columns * rows; i++)
            {
                var (sum, cover) = (Vector3.Zero, 0f);
                for (var j = 0; j < Fine * Fine; j++)
                {
                    var c = colors[(i / columns * Fine + j / Fine) * w + i % columns * Fine + j % Fine];
                    (sum, cover) = (sum + new Vector3(c.X, c.Y, c.Z) * c.W, cover + c.W);
                }
                if (cover <= 0)
                    continue;
                sum /= cover;
                (pixels[4 * i], pixels[4 * i + 1], pixels[4 * i + 2], pixels[4 * i + 3]) = ((byte)MathF.Round(sum.X * 255), (byte)MathF.Round(sum.Y * 255), (byte)MathF.Round(sum.Z * 255), (byte)MathF.Round(cover * 255 / (Fine * Fine)));
            }
            return pixels;
        }
    }

    static Vector3 Light(string rgb) => new Vector3(int.Parse(rgb.AsSpan(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture), int.Parse(rgb.AsSpan(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture),
        int.Parse(rgb.AsSpan(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture)) / 255;

    List<(Vector3 Direction, Vector3 Color, bool Shines)> Lights() =>
        [.. scene.Elements(OdfNs.Dr3d + "light").Where(l => (string?)l.Attribute(OdfNs.Dr3d + "enabled") != "false").Select(l => (Direction: Point(l, "direction", Vector3.UnitZ), Color: OdfUnits.Color((string?)l.Attribute(OdfNs.Dr3d + "diffuse-color")),
            Shines: (string?)l.Attribute(OdfNs.Dr3d + "specular") == "true")).Where(l => l.Color != null && l.Direction.LengthSquared() > 1e-9f).Select(l => (Vector3.Normalize(l.Direction), Light(l.Color!), l.Shines))];

    /// <summary>The way a flat face looks, by the area its outlines take in each plane.</summary>
    static Vector3 Normal(Vector3[][] outlines)
    {
        var (best, most) = (Vector3.UnitZ, 0f);
        foreach (var outline in outlines)
        {
            var sum = Vector3.Zero;
            for (var i = 0; i < outline.Length; i++)
                sum += Vector3.Cross(outline[i] - outline[0], outline[(i + 1) % outline.Length] - outline[0]);
            if (sum.Length() > most)
                (best, most) = (Vector3.Normalize(sum), sum.Length());
        }
        return best;
    }

    /// <summary>Three corners of a face that lie well apart.</summary>
    static (Vector3 A, Vector3 B, Vector3 C) Three(Vector3[][] outlines)
    {
        if (outlines is [{ Length: 3 } only])
            return (only[0], only[1], only[2]);
        var all = outlines.SelectMany(o => o).ToList();
        var a = all[0];
        var b = all.MaxBy(p => (p.X - a.X) * (p.X - a.X) + (p.Y - a.Y) * (p.Y - a.Y));
        return (a, b, all.MaxBy(p => Math.Abs((b.X - a.X) * (p.Y - a.Y) - (p.X - a.X) * (b.Y - a.Y))));
    }
}
