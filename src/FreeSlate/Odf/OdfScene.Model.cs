using System.Numerics;
using System.Text.Json.Nodes;
using System.Xml.Linq;
using FreeSlate.Models;

namespace FreeSlate.Odf;

/// <summary>
/// A scene as a model file, which Office takes in and turns: every body with the colors the scene's lights give it, so that
/// it looks as in its own program; the camera stands before it as the scene's does. The scene's own markup goes along in the
/// file for the way back.
/// </summary>
partial class OdfScene
{
    /// <summary>The scene's file, how a document shows it, and its picture; null where nothing can be seen.</summary>
    /// <param name="width">The width of its room in points.</param>
    /// <param name="height">The height of its room in points.</param>
    /// <param name="made">What the document's scenes became so far: many of them are the same body at another place.</param>
    /// <param name="master">Whether the scene stands on a master page, whose styles are others.</param>
    public static (byte[] Model, ModelView View, byte[] Picture)? Body(XElement scene, double width, double height, Func<XElement, OdfLook> lookOf, OdfPaint paint, Dictionary<string, Seen?> made, bool master)
    {
        if (width < 0.5 || height < 0.5)
            return null;
        var plain = new XElement(scene);
        plain.Attributes().Where(a => a.Name.Namespace == OdfNs.Text || a.Name.LocalName is "x" or "y" or "name" or "z-index" or "id").Remove();
        var key = FormattableString.Invariant($"{master} {width:R} {height:R} ") + plain.ToString(SaveOptions.DisableFormatting);
        if (!made.TryGetValue(key, out var seen))
            made[key] = seen = Made();
        return seen != null ? (ModelWriter.Write(seen.Parts, new JsonObject { ["odfScene"] = scene.ToString(SaveOptions.DisableFormatting) }), seen.View, seen.Picture) : null;

        Seen? Made()
        {
            var body = new OdfScene(scene, lookOf, paint);
            body.Gather(scene, Matrix4x4.Identity, 0);
            return body.faces.Count > 0 && body.Draw(width, height) is { } picture && body.Solid(width, height) is var (parts, view) ? new Seen(parts, view, picture) : null;
        }
    }

    /// <summary>A scene as a model's bodies, how they are looked at, and its picture.</summary>
    public sealed record Seen(List<ModelFile.Part> Parts, ModelView View, byte[] Picture);

    (List<ModelFile.Part> Parts, ModelView View)? Solid(double width, double height)
    {
        if (Looked() is not { } sight)
            return null;
        var (left, top, wide, tall) = sight.Box;
        // Model files look the same across and down; what a room draws out of shape is drawn out in the bodies themselves,
        // and so is what the camera has beside its middle.
        var each = Math.Sqrt(wide / width * (tall / height));
        var (stretchX, stretchY) = ((float)(width * each / wide), (float)(height * each / tall));
        var (asideX, asideY) = (left + wide / 2, -(top + tall / 2));
        var seen = faces.Select(f => f.Outlines.Select(o => o.Select(sight.Seen).ToArray()).ToArray()).ToList();
        var points = seen.SelectMany(f => f).SelectMany(o => o).ToList();
        var middle = (points.Min(p => p.Z) + points.Max(p => p.Z)) / 2;
        Vector3 Out(Vector3 p) => sight.Far
            ? new((p.X + asideX * p.Z) * stretchX, (p.Y + asideY * p.Z) * stretchY, p.Z - middle)
            : new((p.X - asideX) * stretchX, (p.Y - asideY) * stretchY, p.Z - middle);
        var round = points.Max(p => Out(p).Length());
        if (!(round > 0) || !float.IsFinite(round))
            return null;

        var lit = Lit();
        var made = new Dictionary<int, Pile>();
        var edges = 0;
        for (var i = 0; i < faces.Count; i++)
        {
            var face = faces[i];
            if (face.Matter.Opacity > 0 && seen[i].Any(o => o.Length > 2))
                Cover(face, seen[i]);
            if (face.Matter.Edge is not { } color || !face.Edged || edges > 20_000)
                continue;
            foreach (var outline in seen[i])
            {
                for (var k = 0; k < (outline.Length > 2 ? outline.Length : 1); k++, edges++)
                    Rod(Out(outline[k]), Out(outline[(k + 1) % outline.Length]), new(Bright(color), 1), face.Matter.EdgeWidth);
            }
        }
        var unit = 1 / (2 * round);
        var plain = ModelFile.Material.Plain with { Metallic = 0, Unlit = true, TwoSided = true };
        var parts = made.Where(m => m.Value.Corners.Count > 0).OrderByDescending(m => m.Key).Select(m => new ModelFile.Part([.. m.Value.Points], null, null, null, null, [.. m.Value.Colors], [.. m.Value.Corners],
            m.Key >= 1000 ? plain : plain with { Alpha = 'B' })).ToList();
        if (parts.Count == 0)
            return null;

        // The camera's angle is as wide as a ball round all bodies needs, that nothing is cut off when they turn.
        var distance = sight.Far ? -middle : round * 4;
        var half = sight.Far ? round < distance * 0.9f ? Math.Tan(Math.Asin(round / distance)) : 2.2 : round;
        half = Math.Max(half, Math.Max(wide * stretchX, tall * stretchY) / 2);
        var office = ModelView.New(parts);
        return (parts, office with
        {
            Unit = unit,
            Before = default,
            Eye = new(0, 0, distance * unit),
            Field = sight.Far ? Math.Atan(half) * 360 / Math.PI : 0,
            Share = 1 / (2 * half * unit),
            Frame = (width * 12700, height * 12700),
            Viewport = 2 * half / each * 12700,
        });

        Pile Holder(float opacity)
        {
            var key = (int)Math.Round(opacity * 1000);
            if (!made.TryGetValue(key, out var holder))
                made[key] = holder = new();
            return holder;
        }

        void Cover(Face face, Vector3[][] at)
        {
            var into = Holder(face.Matter.Opacity);
            var center = at[0].Aggregate(Vector3.Zero, (x, y) => x + y) / at[0].Length;
            var normal = Normal(at);
            // Faces are lit on the side one sees.
            Vector4 Color(Vector3 way, bool flat) => new(Bright(lit(face.Matter, (flat || way.Z < 0) && Vector3.Dot(way, sight.Far ? -center : Vector3.UnitZ) < 0 ? -way : way)), face.Matter.Opacity);
            if (face.Normals is { Length: 3 } && at is [{ Length: 3 } three])
            {
                // Round ones in so many pieces that the light runs smoothly over them.
                var ways = face.Normals.Select(n => sight.Way(Vector3.TransformNormal(n, sight.Own))).ToArray();
                var widest = Math.Acos(Math.Clamp(Math.Min(Vector3.Dot(ways[0], ways[1]), Math.Min(Vector3.Dot(ways[1], ways[2]), Vector3.Dot(ways[2], ways[0]))), -1, 1));
                var pieces = Math.Clamp((int)Math.Ceiling(widest / 0.1), 1, Math.Clamp((int)Math.Sqrt(100_000.0 / faces.Count), 1, 16));
                var made = new List<int>();
                for (var i = 0; i <= pieces; i++)
                {
                    for (var j = 0; j <= pieces - i; j++)
                    {
                        var (s, t) = ((float)i / pieces, (float)j / pieces);
                        made.Add(into.At(Out(three[0] + s * (three[1] - three[0]) + t * (three[2] - three[0])), Color(Vector3.Normalize(ways[0] + s * (ways[1] - ways[0]) + t * (ways[2] - ways[0])), false)));
                    }
                }
                for (var (i, row) = (0, 0); i < pieces; row += pieces - i + 1, i++)
                {
                    for (var j = 0; j < pieces - i; j++)
                    {
                        var below = row + pieces - i + 1;
                        into.Triangle(made[row + j], made[below + j], made[row + j + 1]);
                        if (j < pieces - i - 1)
                            into.Triangle(made[below + j], made[below + j + 1], made[row + j + 1]);
                    }
                }
                return;
            }
            // Flat ones by the plane they lie most in.
            var (a, b, c) = (Math.Abs(normal.X), Math.Abs(normal.Y), Math.Abs(normal.Z));
            Vector2 Down(Vector3 p) => a >= b && a >= c ? new(p.Y, p.Z) : b >= c ? new(p.Z, p.X) : new(p.X, p.Y);
            var color = Color(normal, true);
            var outlines = at.Where(o => o.Length > 2).ToArray();
            var points = outlines.SelectMany(o => o).Select(p => into.At(Out(p), color)).ToArray();
            var corners = Triangles.Of([.. outlines.Select(o => o.Select(Down).ToArray())]);
            for (var i = 0; i + 2 < corners.Count; i += 3)
                into.Triangle(points[corners[i]], points[corners[i + 1]], points[corners[i + 2]]);
        }

        // A line as a rod as thick as it shows in the middle of the scene.
        void Rod(Vector3 a, Vector3 b, Vector4 color, double thick)
        {
            var along = b - a;
            if (along.LengthSquared() < 1e-12f)
                return;
            along = Vector3.Normalize(along);
            var half = (float)(Math.Max(0.75, thick) * each * (sight.Far ? -middle : 1) / 2);
            var side = Vector3.Normalize(Vector3.Cross(along, Math.Abs(along.Z) < 0.9f ? Vector3.UnitZ : Vector3.UnitX)) * half;
            var other = Vector3.Cross(along, side);
            var into = Holder(1);
            var e = ((Vector3[])[a - along * half, b + along * half]).SelectMany(end => (Vector3[])[end + side + other, end - side + other, end - side - other, end + side - other]).Select(p => into.At(p, color)).ToArray();
            for (var i = 0; i < 4; i++)
            {
                var next = (i + 1) % 4;
                into.Triangle(e[i], e[next], e[4 + i]);
                into.Triangle(e[next], e[4 + next], e[4 + i]);
            }
            foreach (var (one, two, three) in ((int, int, int)[])[(0, 2, 1), (0, 3, 2), (4, 5, 6), (4, 6, 7)])
                into.Triangle(e[one], e[two], e[three]);
        }
    }

    /// <summary>Triangles that share their corners.</summary>
    sealed class Pile
    {
        readonly Dictionary<(Vector3 Point, Vector4 Color), int> known = [];

        public List<Vector3> Points { get; } = [];
        public List<Vector4> Colors { get; } = [];
        public List<int> Corners { get; } = [];

        public int At(Vector3 point, Vector4 color)
        {
            if (!known.TryGetValue((point, color), out var index))
            {
                known[(point, color)] = index = Points.Count;
                Points.Add(point);
                Colors.Add(color);
            }
            return index;
        }

        public void Triangle(int a, int b, int c)
        {
            if (a != b && b != c && c != a)
                Corners.AddRange([a, b, c]);
        }
    }

    /// <summary>The color a surface needs that is to look like this one: Office shows colors without light by its own curve.</summary>
    static Vector3 Bright(Vector3 shown)
    {
        static float Of(float wanted)
        {
            var at = Math.Clamp(wanted, 0, 1) * (bright.Length - 1);
            var below = Math.Min((int)at, bright.Length - 2);
            return bright[below] + (at - below) * (bright[below + 1] - bright[below]);
        }
        return new(Of(shown.X), Of(shown.Y), Of(shown.Z));
    }

    /// <summary>The curve turned round, for shades in equal steps from black to white.</summary>
    static readonly float[] bright = [.. Enumerable.Range(0, 4097).Select(i =>
    {
        var (low, high) = (0f, 1f);
        for (var k = 0; k < 24; k++)
        {
            var half = (low + high) / 2;
            (low, high) = Studio.Shown(new(half)).X < i / 4096f ? (half, high) : (low, half);
        }
        return (low + high) / 2;
    })];
}
