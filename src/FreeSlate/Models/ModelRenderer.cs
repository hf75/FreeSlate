using System.Numerics;
using System.Runtime.CompilerServices;

namespace FreeSlate.Models;

/// <summary>
/// Draws a model into a picture as PowerPoint does: each surface lit by the document's lights and Office's studio (see
/// <see cref="Studio"/>), with its pictures, seen by the document's camera. The player draws models that move with the same
/// rules on the graphics card (Resources/model3d.js); this one needs none.
/// </summary>
static class ModelRenderer
{
    /// <summary>Where in a point of the picture its four samples lie: smooth edges in every direction.</summary>
    static readonly (float X, float Y)[] Samples = [(0.375f, 0.125f), (0.875f, 0.375f), (0.125f, 0.625f), (0.625f, 0.875f)];

    /// <summary>A corner as the camera sees it, with what a surface has there.</summary>
    struct Corner
    {
        public Vector4 Clip;
        public Vector3 World, Normal;
        public Vector4 Tangent, Color;
        public Vector2 Place, More;

        public static Corner Between(in Corner a, in Corner b, float t) => new()
        {
            Clip = Vector4.Lerp(a.Clip, b.Clip, t),
            World = Vector3.Lerp(a.World, b.World, t),
            Normal = Vector3.Lerp(a.Normal, b.Normal, t),
            Tangent = Vector4.Lerp(a.Tangent, b.Tangent, t),
            Color = Vector4.Lerp(a.Color, b.Color, t),
            Place = Vector2.Lerp(a.Place, b.Place, t),
            More = Vector2.Lerp(a.More, b.More, t),
        };
    }

    /// <summary>A model file's picture (PNG) as its markup shows it; null where the file cannot be read.</summary>
    public static byte[]? Picture(byte[] file, ModelView view, int width, int height)
    {
        try
        {
            var model = ModelFile.Read(file);
            var poster = view.Poster is var (animation, moment) && model.Animations > 0 ? (Animation: Math.Min(animation, model.Animations - 1), Moment: moment) : ((int Animation, double Moment)?)null;
            var parts = poster is { } p ? model.Parts(p.Animation, p.Moment * model.Length(p.Animation)) : model.Parts();
            return Metafiles.Png.Encode(width, height, Draw(parts, view, width, height));
        }
        catch (InvalidDataException)
        {
            return null;
        }
    }

    /// <summary>The model as a picture of so many points, top-down, four bytes each; clear where nothing of it is.</summary>
    public static byte[] Draw(IReadOnlyList<ModelFile.Part> parts, ModelView view, int width, int height)
    {
        var (placing, seeing) = (view.Placing, view.Seeing);
        var turning = ModelFile.Turning(placing);
        var mirrored = placing.GetDeterminant() < 0;
        var distance = Vector3.Distance(view.Eye, view.LookAt);
        var (near, far) = (Math.Max(distance / 1000, 1e-4f), distance * 100 + 100);
        // The angle spans the viewport, of which the frame shows the middle; nothing is drawn beyond the viewport.
        var reach = view.Field > 0 ? 1 / Math.Tan(view.Field * Math.PI / 360) : 2 * view.Share;
        var (across, down) = ((float)(reach * view.Viewport / view.Frame.Width), (float)(reach * view.Viewport / view.Frame.Height));
        var (left, top) = view.Window ? (0, 0) : ((int)Math.Round(Math.Max(0, (view.Frame.Width - view.Viewport) / 2 / view.Frame.Width * width)), (int)Math.Round(Math.Max(0, (view.Frame.Height - view.Viewport) / 2 / view.Frame.Height * height)));
        var (right, bottom) = (width - left, height - top);
        var depths = new float[width * height * 4];
        Array.Fill(depths, float.PositiveInfinity);
        var colors = new Vector4[width * height * 4];

        foreach (var clear in (bool[])[false, true])
        {
            foreach (var part in parts.Where(p => p.Material.Alpha == 'B' == clear))
                Paint(part);
        }

        var result = new byte[width * height * 4];
        for (var i = 0; i < width * height; i++)
        {
            var sum = colors[4 * i] + colors[4 * i + 1] + colors[4 * i + 2] + colors[4 * i + 3];
            if (sum.W <= 0)
                continue;
            (result[4 * i], result[4 * i + 1], result[4 * i + 2], result[4 * i + 3]) =
                ((byte)MathF.Round(Math.Clamp(sum.X / sum.W, 0, 1) * 255), (byte)MathF.Round(Math.Clamp(sum.Y / sum.W, 0, 1) * 255), (byte)MathF.Round(Math.Clamp(sum.Z / sum.W, 0, 1) * 255), (byte)MathF.Round(sum.W / 4 * 255));
        }
        return result;

        void Paint(ModelFile.Part part)
        {
            var made = new Corner[part.Points.Length];
            for (var i = 0; i < made.Length; i++)
            {
                var world = Vector3.Transform(part.Points[i], placing);
                var seen = Vector3.Transform(world, seeing);
                made[i] = new Corner
                {
                    Clip = view.Field > 0 ? new(seen.X * across, seen.Y * down, ((far + near) * seen.Z + 2 * far * near) / (near - far), -seen.Z) : new(seen.X * across, seen.Y * down, (-2 * seen.Z - far - near) / (far - near), 1),
                    World = world,
                    Normal = part.Normals != null ? Vector3.TransformNormal(part.Normals[i], turning) : default,
                    Tangent = part.Tangents is { } t ? new(Vector3.TransformNormal(new(t[i].X, t[i].Y, t[i].Z), placing), t[i].W) : default,
                    Color = part.Colors?[i] ?? Vector4.One,
                    Place = part.Places?[i] ?? default,
                    More = part.MorePlaces?[i] ?? default,
                };
            }
            Span<Corner> cut = new Corner[4];
            for (var i = 0; i + 2 < part.Corners.Length; i += 3)
            {
                var (a, b, c) = (made[part.Corners[i]], made[part.Corners[i + 1]], made[part.Corners[i + 2]]);
                // What lies behind the camera's nearest plane is cut off.
                var (da, db, dc) = (a.Clip.Z + a.Clip.W, b.Clip.Z + b.Clip.W, c.Clip.Z + c.Clip.W);
                if (da >= 0 && db >= 0 && dc >= 0)
                {
                    Triangle(part, a, b, c);
                    continue;
                }
                if (da < 0 && db < 0 && dc < 0)
                    continue;
                var count = 0;
                foreach (var (p, q, dp, dq) in (ReadOnlySpan<(Corner, Corner, float, float)>)[(a, b, da, db), (b, c, db, dc), (c, a, dc, da)])
                {
                    if (dp >= 0)
                        cut[count++] = p;
                    if (dp >= 0 != dq >= 0)
                        cut[count++] = Corner.Between(p, q, dp / (dp - dq));
                }
                for (var k = 2; k < count; k++)
                    Triangle(part, cut[0], cut[k - 1], cut[k]);
            }
        }

        void Triangle(ModelFile.Part part, in Corner a, in Corner b, in Corner c)
        {
            var material = part.Material;
            var (wa, wb, wc) = (1 / a.Clip.W, 1 / b.Clip.W, 1 / c.Clip.W);
            var (ax, ay) = ((a.Clip.X * wa + 1) / 2 * width, (1 - a.Clip.Y * wa) / 2 * height);
            var (bx, by) = ((b.Clip.X * wb + 1) / 2 * width, (1 - b.Clip.Y * wb) / 2 * height);
            var (cx, cy) = ((c.Clip.X * wc + 1) / 2 * width, (1 - c.Clip.Y * wc) / 2 * height);
            var area = (double)(bx - ax) * (cy - ay) - (double)(cx - ax) * (by - ay);
            if (area == 0 || !double.IsFinite(area))
                return;
            // Corners against the clock are the front; down the picture goes the other way than up in the scene.
            var front = area < 0 != mirrored;
            if (!front && !material.TwoSided)
                return;
            var (fromX, toX) = (Math.Max(left, (int)MathF.Floor(Math.Min(ax, Math.Min(bx, cx)))), Math.Min(right - 1, (int)MathF.Ceiling(Math.Max(ax, Math.Max(bx, cx)))));
            var (fromY, toY) = (Math.Max(top, (int)MathF.Floor(Math.Min(ay, Math.Min(by, cy)))), Math.Min(bottom - 1, (int)MathF.Ceiling(Math.Max(ay, Math.Max(by, cy)))));
            var share = 1 / area;
            // The shares of the corners at a point of the picture, which go evenly along it.
            (double B, double C) At(double x, double y) => (((x - ax) * (cy - ay) - (cx - ax) * (y - ay)) * share, ((bx - ax) * (y - ay) - (x - ax) * (by - ay)) * share);
            var (za, zb, zc) = (a.Clip.Z * wa, b.Clip.Z * wb, c.Clip.Z * wc);
            Span<bool> hit = stackalloc bool[4];
            Span<float> deep = stackalloc float[4];
            for (var y = fromY; y <= toY; y++)
            {
                for (var x = fromX; x <= toX; x++)
                {
                    var (hits, mx, my) = (0, 0f, 0f);
                    for (var s = 0; s < 4; s++)
                    {
                        var (sx, sy) = Samples[s];
                        var (sb, sc) = At(x + sx, y + sy);
                        var sa = 1 - sb - sc;
                        hit[s] = false;
                        // Of two triangles that share an edge only one has the points on it.
                        if (sa < 0 || sb < 0 || sc < 0 || sa == 0 && !First(cx - bx, cy - by) || sb == 0 && !First(ax - cx, ay - cy) || sc == 0 && !First(bx - ax, by - ay))
                            continue;
                        deep[s] = (float)(sa * za + sb * zb + sc * zc);
                        if (deep[s] >= depths[(y * width + x) * 4 + s] || deep[s] > 1)
                            continue;
                        hit[s] = true;
                        (hits, mx, my) = (hits + 1, mx + sx, my + sy);
                    }
                    if (hits == 0)
                        continue;
                    // The surface once for all samples, at their middle.
                    var color = Shade(part, a, b, c, wa, wb, wc, At, x + mx / hits, y + my / hits, front);
                    if (color.W < 0)
                        continue;
                    for (var s = 0; s < 4; s++)
                    {
                        if (!hit[s])
                            continue;
                        var at = (y * width + x) * 4 + s;
                        if (material.Alpha == 'B')
                            colors[at] = new Vector4(color.X * color.W, color.Y * color.W, color.Z * color.W, color.W) + colors[at] * (1 - color.W);
                        else
                            (colors[at], depths[at]) = (new(color.X, color.Y, color.Z, 1), deep[s]);
                    }
                }
            }

            bool First(float dx, float dy) => area > 0 ? dy < 0 || dy == 0 && dx > 0 : dy > 0 || dy == 0 && dx < 0;
        }

        // The color of a surface at a place of the picture; less than no opacity where it has a hole.
        Vector4 Shade(ModelFile.Part part, in Corner a, in Corner b, in Corner c, float wa, float wb, float wc, Func<double, double, (double B, double C)> at, float x, float y, bool front)
        {
            var material = part.Material;
            var (sa, sb, sc) = Shares(at(x, y), wa, wb, wc);
            var (xa, xb, xc) = Shares(at(x + 1, y), wa, wb, wc);
            var (ya, yb, yc) = Shares(at(x, y + 1), wa, wb, wc);
            var (fine, broad) = (sa * a.Place + sb * b.Place + sc * c.Place, sa * a.More + sb * b.More + sc * c.More);
            var steps = ((xa - sa) * a.Place + (xb - sb) * b.Place + (xc - sc) * c.Place, (ya - sa) * a.Place + (yb - sb) * b.Place + (yc - sc) * c.Place);
            var moreSteps = ((xa - sa) * a.More + (xb - sb) * b.More + (xc - sc) * c.More, (ya - sa) * a.More + (yb - sb) * b.More + (yc - sc) * c.More);
            Vector4 Of(ModelFile.Texture texture) => texture.Places == 1 ? Sample(texture, broad, moreSteps.Item1, moreSteps.Item2) : Sample(texture, fine, steps.Item1, steps.Item2);

            var color = material.Color * (sa * a.Color + sb * b.Color + sc * c.Color);
            if (material.ColorPicture is { } picture && Of(picture) is var t)
                color *= new Vector4(Studio.Linear(t.X), Studio.Linear(t.Y), Studio.Linear(t.Z), t.W);
            if (material.Alpha == 'M' && color.W < material.Cutoff)
                return new(0, 0, 0, -1);
            var (plain, opacity) = (new Vector3(color.X, color.Y, color.Z), material.Alpha == 'B' ? color.W : 1);
            if (material.Unlit)
                return new(Studio.Shown(plain), opacity);
            var (metal, rough) = (material.Metallic, material.Roughness);
            if (material.MetalPicture is { } both && Of(both) is var m)
                (metal, rough) = (metal * m.Z, rough * m.Y);
            (metal, rough) = (Math.Clamp(metal, 0, 1), Math.Clamp(rough, 0, 1));

            var world = sa * a.World + sb * b.World + sc * c.World;
            var viewer = Vector3.Normalize(view.Eye - world);
            var flat = Vector3.Normalize(Vector3.Cross(b.World - a.World, c.World - a.World));
            var normal = part.Normals != null ? Vector3.Normalize(sa * a.Normal + sb * b.Normal + sc * c.Normal) : mirrored ? -flat : flat;
            if (!front || part.Normals == null && Vector3.Dot(normal, viewer) < 0)
                normal = part.Normals == null && Vector3.Dot(normal, viewer) >= 0 ? normal : -normal;
            if (material.NormalPicture is { } bumps)
            {
                Vector3 along, aside;
                if (part.Tangents != null)
                {
                    var tangent = sa * a.Tangent + sb * b.Tangent + sc * c.Tangent;
                    along = Vector3.Normalize(new(tangent.X, tangent.Y, tangent.Z));
                    aside = Vector3.Cross(normal, along) * tangent.W;
                }
                else
                {
                    var (dx, dy) = ((xa - sa) * a.World + (xb - sb) * b.World + (xc - sc) * c.World, (ya - sa) * a.World + (yb - sb) * b.World + (yc - sc) * c.World);
                    // Down the picture, where the graphics card goes up.
                    var (sx, sy) = bumps.Places == 1 ? moreSteps : steps;
                    (dy, sy) = (-dy, -sy);
                    var (q1, q2) = (Vector3.Cross(dy, normal), Vector3.Cross(normal, dx));
                    (along, aside) = (q1 * sx.X + q2 * sy.X, q1 * sx.Y + q2 * sy.Y);
                    var longest = Math.Max(along.LengthSquared(), aside.LengthSquared());
                    if (longest > 0)
                        (along, aside) = (along / MathF.Sqrt(longest), aside / MathF.Sqrt(longest));
                }
                var bump = Of(bumps);
                var turned = (bump.X * 2 - 1) * material.NormalScale * along + (bump.Y * 2 - 1) * material.NormalScale * aside + (bump.Z * 2 - 1) * normal;
                normal = turned.LengthSquared() > 1e-12f ? Vector3.Normalize(turned) : normal;
            }

            var dull = plain * (1 - metal);
            var head = Vector3.Lerp(new(0.04f), plain, metal);
            var alpha = Math.Max(rough * rough, 0.002f);
            var (a2, k) = (alpha * alpha, (rough + 1) * (rough + 1) / 8);
            var straight = Math.Clamp(Math.Abs(Vector3.Dot(normal, viewer)), 0.001f, 1);
            var light = Vector3.Zero;
            foreach (var lamp in view.Lights)
            {
                Vector3 way;
                var strength = 1f;
                if (lamp.Kind == ModelLight.Way.Straight)
                    way = Vector3.Normalize(lamp.At - lamp.Toward);
                else
                {
                    var toward = lamp.At - world;
                    var square = Math.Max(toward.LengthSquared(), 1e-8f);
                    way = toward / MathF.Sqrt(square);
                    strength = 1 / square;
                    if (lamp.Kind == ModelLight.Way.Spot)
                    {
                        var edge = MathF.Cos(lamp.Cone * MathF.PI / 360);
                        var inside = Math.Clamp((Vector3.Dot(-way, Vector3.Normalize(lamp.Toward - lamp.At)) - edge) / Math.Max(1e-6f, (1 - edge) * 0.1f), 0, 1);
                        strength *= inside * inside * (3 - 2 * inside);
                    }
                }
                var falling = Math.Clamp(Vector3.Dot(normal, way), 0, 1);
                if (falling <= 0)
                    continue;
                var half = Vector3.Normalize(way + viewer);
                var (nh, vh) = (Math.Clamp(Vector3.Dot(normal, half), 0, 1), Math.Clamp(Vector3.Dot(viewer, half), 0, 1));
                var fresnel = head + (Vector3.One - head) * Fifth(1 - vh);
                var d = nh * nh * (a2 - 1) + 1;
                var gleam = a2 / (MathF.PI * d * d) * (0.25f / ((falling * (1 - k) + k) * (straight * (1 - k) + k)));
                light += lamp.Color * strength * falling * (dull * (Studio.Lights / MathF.PI) + fresnel * (gleam * (Studio.Gleam + (1 - Studio.Gleam) * metal)));
            }
            var shade = material.ShadePicture is { } shades ? 1 + (Of(shades).X - 1) * material.ShadeStrength : 1;
            light += (Studio.Falling(normal) * (Studio.Room / MathF.PI) + Studio.Ambient * view.Ambient) * dull * shade;
            var split = Studio.Split(straight, rough);
            var gloss = Studio.Gloss(rough);
            var thrown = (head * split.X + new Vector3(split.Y)) * (Vector3.One + head * (1 / Math.Max(split.X + split.Y, 1e-3f) - 1));
            light += Studio.Mirrored(Vector3.Reflect(-viewer, normal), rough) * thrown * ((gloss + (1 - gloss) * metal) * shade);
            var glow = material.Emissive;
            if (material.EmissivePicture is { } glowing && Of(glowing) is var g)
                glow *= new Vector3(Studio.Linear(g.X), Studio.Linear(g.Y), Studio.Linear(g.Z));
            return new(Studio.Shown(light + glow * Studio.Glow), opacity);
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    static float Fifth(float value) => value * value * (value * value) * value;

    /// <summary>The corners' shares of a surface where they have these of the picture: what is far away takes less of it.</summary>
    static (float A, float B, float C) Shares((double B, double C) flat, float wa, float wb, float wc)
    {
        var (a, b, c) = ((1 - flat.B - flat.C) * wa, flat.B * wb, flat.C * wc);
        var sum = a + b + c;
        return sum == 0 ? (1, 0, 0) : ((float)(a / sum), (float)(b / sum), (float)(c / sum));
    }

    static Vector4 Sample(ModelFile.Texture texture, Vector2 place, Vector2 across, Vector2 down)
    {
        var levels = texture.Picture.Levels;
        var size = new Vector2(levels[0].Width, levels[0].Height);
        var points = Math.Max((across * size).LengthSquared(), (down * size).LengthSquared());
        var level = points > 1 ? Math.Min(MathF.Log2(points) / 2, levels.Count - 1) : 0;
        if (texture.Crisp && level == 0)
            return Point(levels[0], (int)MathF.Floor(place.X * size.X), (int)MathF.Floor(place.Y * size.Y));
        var first = (int)level;
        var value = Smooth(levels[first]);
        return level > first ? Vector4.Lerp(value, Smooth(levels[first + 1]), level - first) : value;

        Vector4 Smooth((int Width, int Height, byte[] Rgba) picture)
        {
            var (x, y) = (place.X * picture.Width - 0.5f, place.Y * picture.Height - 0.5f);
            var (x0, y0) = ((int)MathF.Floor(x), (int)MathF.Floor(y));
            return Vector4.Lerp(Vector4.Lerp(Point(picture, x0, y0), Point(picture, x0 + 1, y0), x - x0), Vector4.Lerp(Point(picture, x0, y0 + 1), Point(picture, x0 + 1, y0 + 1), x - x0), y - y0);
        }

        Vector4 Point((int Width, int Height, byte[] Rgba) picture, int x, int y)
        {
            var at = (Within(y, picture.Height, texture.Down) * picture.Width + Within(x, picture.Width, texture.Across)) * 4;
            var p = picture.Rgba;
            return new Vector4(p[at], p[at + 1], p[at + 2], p[at + 3]) / 255;
        }

        // Beyond its edges a picture stands still, is mirrored or begins again.
        static int Within(int at, int size, int how) => how switch
        {
            33071 => Math.Clamp(at, 0, size - 1),
            33648 => ((at % (2 * size) + 2 * size) % (2 * size)) is var i && i < size ? i : 2 * size - 1 - i,
            _ => (at % size + size) % size,
        };
    }
}
