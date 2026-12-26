using System.Xml.Linq;

namespace FreeSlate.Drawing;

/// <summary>
/// Lighting of 3D shapes (catalog: effect.scene3d): per channel, a color becomes color · diffuse + specular. The lights
/// stay with the scene while the camera turns about the shape, so a face's diffuse light depends only on its normal in
/// the scene. Every light rig and material was fitted to PowerPoint's rendering of extruded cubes and cylinders and of
/// tilted bevels seen from many sides, and of cubes seen from 25 sides on black and gray slides, rendered in two base
/// colors so that diffuse and specular separate per channel: Lambert diffuse and Phong highlights (Blinn for the
/// legacy and powder materials) with one shininess per material; materials add highlights tinted by the surface
/// (metals), darken the diffuse light towards the silhouette and add white there (metals, dkEdge, softEdge, powders),
/// mix white into the surface color (powder); translucent materials let the background through (see
/// <see cref="Opacity"/>).
/// Normals use x right, y down and z towards the front. The rig turns with a:lightRig/@dir (45° steps clockwise from
/// t) and a:lightRig/a:rot.
/// </summary>
public sealed record Lighting
{
    public sealed record Light((double X, double Y, double Z) Direction, (double R, double G, double B) Diffuse, (double R, double G, double B) Specular);

    public required IReadOnlyList<Light> Lights { get; init; }
    public required (double R, double G, double B) Ambient { get; init; }
    public required double Shininess { get; init; }

    /// <summary>How much of the highlights is white (added) and how much tinted by the surface color (multiplied).</summary>
    public double White { get; init; } = 1;

    /// <summary>See <see cref="White"/>.</summary>
    public double Tint { get; init; }

    /// <summary>The diffuse light fades towards the silhouette: it is multiplied by 1 − Strength · (1 − n·v)^Power.</summary>
    public (double Strength, double Power) Edge { get; init; } = (0, 1);

    /// <summary>White added to every face, and more towards the silhouette: Base + Rim · (1 − n·v)^<see cref="SheenPower"/>.</summary>
    public (double Base, double Rim) Sheen { get; init; }

    /// <summary>See <see cref="Sheen"/>.</summary>
    public double SheenPower { get; init; } = 1;

    /// <summary>The share of the diffuse light that falls on the surface as white instead of its color (powder's pastel look).</summary>
    public double Pastel { get; init; }

    /// <summary>
    /// Translucent materials (clear, translucentPowder) let what lies behind a face show through: the face's opacity
    /// is Base + Facing · (n·v), the same in every channel; null for opaque materials. Only the faces towards the eye
    /// are drawn (measured: a clear box shows the background through one face, not two).
    /// </summary>
    public (double Base, double Facing)? Opacity { get; init; }

    /// <summary>Highlights from the half vector between light and eye (Blinn) instead of the reflected light (Phong).</summary>
    public bool HalfVector { get; init; }

    /// <summary>threePt from the top with warmMatte: key light upper left front, fill lower right front, back light lower left behind.</summary>
    public static readonly Lighting Default = new()
    {
        Ambient = (0.0048, 0.0048, 0.0048),
        Shininess = 8.669,
        Lights =
        [
            new((-0.2686, -0.6501, 0.7108), (1.1345, 1.1345, 1.1345), (0.3424, 0.3424, 0.3424)),
            new((0.2499, 0.8483, 0.4669), (0.494, 0.494, 0.494), (0.1446, 0.1446, 0.1446)),
            new((-0.2877, 0.5765, -0.7648), (0.9721, 0.9721, 0.9721), (0.2857, 0.2857, 0.2857)),
        ],
    };

    /// <summary>
    /// The lighting of a shape from its a:scene3d light rig and a:sp3d material; <paramref name="flat"/> for a shape
    /// without a body (no extrusion, bevel or contour), which some materials light differently (see
    /// <see cref="LightRigs.WithMaterial"/>).
    /// </summary>
    public static Lighting For(XElement? scene3d, XElement? sp3d, bool flat = false)
    {
        var rigElement = scene3d?.Element(Ns.A + "lightRig");
        var rig = LightRigs.Get(rigElement?.Str("rig")) ?? Default;
        rig = LightRigs.WithMaterial(rig, sp3d?.Str("prstMaterial"), flat);
        // The rig's direction turns it clockwise in 45° steps, unless a:rot says how it is turned about the view axis (rev) and
        // the other axes (lat, lon), be it not at all (measured in PowerPoint and Word: harsh, flat, threePt and balanced rigs from
        // eight sides with and without a rotation).
        var rot = rigElement?.Element(Ns.A + "rot");
        var rev = rot != null ? (rot.Long("rev") ?? 0) / 60000.0 : (rigElement?.Str("dir") ?? "t") switch
        {
            "tr" => 45, "r" => 90, "br" => 135, "b" => 180, "bl" => 225, "l" => 270, "tl" => 315, _ => 0,
        };
        var lat = (rot.Long("lat") ?? 0) / 60000.0;
        var lon = (rot.Long("lon") ?? 0) / 60000.0;
        return rev == 0 && lat == 0 && lon == 0 ? rig : rig.Turned(lat, lon, rev);
    }

    /// <summary>
    /// The rig kept with the viewer of a camera that turns the scene (legacy cameras, see <see cref="Camera.Legacy"/>):
    /// its lights turned back into the scene by the transpose of the camera's turns about the horizontal and vertical
    /// axes; the turn in the picture plane takes the lights along.
    /// </summary>
    public Lighting WithViewer(Camera camera)
    {
        var r = (camera with { Z = 0 }).Rotation();
        return this with
        {
            Lights = Lights.Select(l =>
            {
                var (x, y, z) = l.Direction;
                return l with { Direction = (r[0] * x + r[3] * y + r[6] * z, r[1] * x + r[4] * y + r[7] * z, r[2] * x + r[5] * y + r[8] * z) };
            }).ToList(),
        };
    }

    /// <summary>The rig turned: about the horizontal axis by lat, the vertical axis by lon, the view axis by rev (clockwise on screen).</summary>
    public Lighting Turned(double lat, double lon, double rev)
    {
        var (a, b, c) = (lat * Math.PI / 180, lon * Math.PI / 180, rev * Math.PI / 180);
        (double X, double Y, double Z) Turn((double X, double Y, double Z) d)
        {
            // lat about x, then lon about y, then rev about z (y down: positive angles turn clockwise on screen;
            // measured: LibreOffice's oox/Scene3d_lightRig_rot_rotation, a harsh rig turned by lat 315° and lon 330°,
            // 81.0 % lon first, 98.8 % lat first, worse with either sign turned).
            var (y1, z1) = (d.Y * Math.Cos(a) - d.Z * Math.Sin(a), d.Y * Math.Sin(a) + d.Z * Math.Cos(a));
            var (x2, z2) = (d.X * Math.Cos(b) + z1 * Math.Sin(b), -d.X * Math.Sin(b) + z1 * Math.Cos(b));
            return (x2 * Math.Cos(c) - y1 * Math.Sin(c), x2 * Math.Sin(c) + y1 * Math.Cos(c), z2);
        }
        return this with { Lights = Lights.Select(l => l with { Direction = Turn(l.Direction) }).ToList() };
    }

    /// <summary>The diffuse factors and the specular amounts (per channel) of a face with normal <paramref name="n"/> seen from <paramref name="v"/>.</summary>
    public ((double R, double G, double B) Diffuse, (double R, double G, double B) Specular) Shade((double X, double Y, double Z) n, (double X, double Y, double Z) v)
    {
        n = Normalize(n);
        v = Normalize(v);
        var diffuse = Ambient;
        (double R, double G, double B) highlight = (0, 0, 0);
        foreach (var light in Lights)
        {
            var (x, y, z) = light.Direction;
            var nl = n.X * x + n.Y * y + n.Z * z;
            if (nl <= 0)
                continue;
            diffuse = (diffuse.R + light.Diffuse.R * nl, diffuse.G + light.Diffuse.G * nl, diffuse.B + light.Diffuse.B * nl);
            double lobe;
            if (HalfVector)
            {
                // Blinn: the normal against the half vector between the light and the eye.
                var h = Normalize((x + v.X, y + v.Y, z + v.Z));
                lobe = Math.Pow(Math.Max(0, n.X * h.X + n.Y * h.Y + n.Z * h.Z), Shininess);
            }
            else
            {
                // Phong: the light reflected about the normal, against the direction to the eye.
                var (rx, ry, rz) = (2 * nl * n.X - x, 2 * nl * n.Y - y, 2 * nl * n.Z - z);
                lobe = Math.Pow(Math.Max(0, rx * v.X + ry * v.Y + rz * v.Z), Shininess);
            }
            highlight = (highlight.R + light.Specular.R * lobe, highlight.G + light.Specular.G * lobe, highlight.B + light.Specular.B * lobe);
        }
        var facing = Math.Clamp(n.X * v.X + n.Y * v.Y + n.Z * v.Z, 0, 1);
        var edge = Edge.Strength == 0 ? 1 : Math.Max(0, 1 - Edge.Strength * Math.Pow(1 - facing, Edge.Power));
        var sheen = Sheen.Base + Sheen.Rim * Math.Pow(1 - facing, SheenPower);
        diffuse = (diffuse.R * edge, diffuse.G * edge, diffuse.B * edge);
        var (colored, white) = (1 - Pastel, Pastel);
        return ((diffuse.R * colored + Tint * highlight.R, diffuse.G * colored + Tint * highlight.G, diffuse.B * colored + Tint * highlight.B),
            (diffuse.R * white + White * highlight.R + sheen, diffuse.G * white + White * highlight.G + sheen, diffuse.B * white + White * highlight.B + sheen));
    }

    /// <summary>The opacity of a face with normal <paramref name="n"/> seen from <paramref name="v"/>: below 1 for translucent materials.</summary>
    public double OpacityAt((double X, double Y, double Z) n, (double X, double Y, double Z) v)
    {
        if (Opacity is not var (bias, facing))
            return 1;
        n = Normalize(n);
        v = Normalize(v);
        return Math.Clamp(bias + facing * Math.Clamp(n.X * v.X + n.Y * v.Y + n.Z * v.Z, 0, 1), 0, 1);
    }

    /// <summary>
    /// A shade for a face drawn with the given opacity: its highlights still add in full, so they brighten the face's
    /// color by highlight / opacity, which saturates at white (measured: clear faces in a highlight blend white with
    /// their opacity, below it the added light does not depend on the opacity).
    /// </summary>
    public static ((double R, double G, double B) Diffuse, (double R, double G, double B) Specular) Through(
        ((double R, double G, double B) Diffuse, (double R, double G, double B) Specular) shade, double opacity) =>
        opacity >= 1 ? shade : Divided(shade, Math.Max(opacity, 1e-6));

    static ((double R, double G, double B) Diffuse, (double R, double G, double B) Specular) Divided(
        ((double R, double G, double B) Diffuse, (double R, double G, double B) Specular) shade, double opacity) =>
        (shade.Diffuse, (shade.Specular.R / opacity, shade.Specular.G / opacity, shade.Specular.B / opacity));

    /// <summary>A color lit by a shade.</summary>
    public static RgbColor Apply(RgbColor color, ((double R, double G, double B) Diffuse, (double R, double G, double B) Specular) shade) => new(
        Math.Clamp(color.R * shade.Diffuse.R + shade.Specular.R, 0, 1),
        Math.Clamp(color.G * shade.Diffuse.G + shade.Specular.G, 0, 1),
        Math.Clamp(color.B * shade.Diffuse.B + shade.Specular.B, 0, 1),
        color.A);

    static (double X, double Y, double Z) Normalize((double X, double Y, double Z) v)
    {
        var length = Math.Sqrt(v.X * v.X + v.Y * v.Y + v.Z * v.Z);
        return length < 1e-12 ? (0, 0, 1) : (v.X / length, v.Y / length, v.Z / length);
    }
}
