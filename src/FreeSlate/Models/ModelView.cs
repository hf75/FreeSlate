using System.Numerics;
using System.Xml.Linq;
using FreeSlate.Drawing;

namespace FreeSlate.Models;

/// <summary>A light on a model: a lamp at a place, one with a cone, or light from a direction; its color times its strength.</summary>
sealed record ModelLight(ModelLight.Way Kind, Vector3 Color, Vector3 At, Vector3 Toward, float Cone)
{
    public enum Way
    {
        Lamp,
        Spot,
        Straight,
    }
}

/// <summary>
/// How a document looks at a model (am3d:model3d): where the camera stands, how the model is placed and turned before it,
/// what lights it, and which part of what the camera sees its frame shows. Lengths in meters, angles in degrees.
/// </summary>
sealed record ModelView
{
    static readonly XNamespace Am3d = Pptx.Model3D.Am3d;
    public const double EmuPerMeter = 36_000_000;

    public Vector3 Eye { get; init; } = new(0, 0, 2.263f);
    public Vector3 LookAt { get; init; }
    public Vector3 Up { get; init; } = Vector3.UnitY;

    /// <summary>The angle the camera sees, from edge to edge of the viewport; 0 for one that shows all things as large whatever their distance.</summary>
    public double Field { get; init; } = 45;

    /// <summary>What part of the viewport's height a meter takes where the camera has no angle.</summary>
    public double Share { get; init; } = 1;

    /// <summary>How long one unit of the model file is.</summary>
    public double Unit { get; init; } = 1;

    public Vector3 Before { get; init; }
    public Vector3 Scale { get; init; } = Vector3.One;

    /// <summary>The model's turn about its axes: about x first, then y, then z.</summary>
    public (double X, double Y, double Z) Turn { get; init; }

    public Vector3 After { get; init; }

    /// <summary>The frame the model shows in, and the edge of the square about its middle the camera's angle spans, in one unit.</summary>
    public (double Width, double Height) Frame { get; init; } = (1, 1);

    public double Viewport { get; init; } = 1;

    /// <summary>Whether the frame itself is the viewport (am3d:winViewport), its height as high as the camera's angle: so once somebody has moved the camera.</summary>
    public bool Window { get; init; }

    public Vector3 Ambient { get; init; }
    public IReadOnlyList<ModelLight> Lights { get; init; } = [];

    /// <summary>The animation whose moment (a share of its length) shows while nothing moves; null for the model at rest.</summary>
    public (int Animation, double Moment)? Poster { get; init; }

    /// <summary>What the markup of a model says of its view.</summary>
    /// <param name="model">The model's element (am3d:model3d).</param>
    /// <param name="width">The frame's width in EMU.</param>
    /// <param name="height">The frame's height in EMU.</param>
    public static ModelView Of(XElement model, long width, long height, ColorContext colors)
    {
        static Vector3 Place(XElement? element, string prefix = "") =>
            new((float)((element.Long(prefix + "x") ?? 0) / EmuPerMeter), (float)((element.Long(prefix + "y") ?? 0) / EmuPerMeter), (float)((element.Long(prefix + "z") ?? 0) / EmuPerMeter));
        static double Ratio(XElement? element, double otherwise) => Pptx.Model3D.Ratio(element) ?? otherwise;
        Vector3 Color(XElement light) => (colors.ResolveChild(light.Element(Am3d + "clr")) ?? RgbColor.White).ToLinear(slides: true) is var c ? new((float)c.R, (float)c.G, (float)c.B) : default;
        var (camera, place) = (model.Element(Am3d + "camera"), model.Element(Am3d + "trans"));
        var (flat, scale, turn) = (camera?.Element(Am3d + "orthographic"), place?.Element(Am3d + "scale"), place?.Element(Am3d + "rot"));
        var ambient = model.Element(Am3d + "ambientLight");
        var poster = model.Descendants(Pptx.Model3D.A3dAnim + "posterFrame").FirstOrDefault();
        return new ModelView
        {
            Eye = camera?.Element(Am3d + "pos") is { } eye ? Place(eye) : new(0, 0, 1),
            LookAt = Place(camera?.Element(Am3d + "lookAt")),
            Up = camera?.Element(Am3d + "up") is { } up && Place(up, "d") is var way && way.LengthSquared() > 0 ? Vector3.Normalize(way) : Vector3.UnitY,
            Field = flat != null ? 0 : (camera?.Element(Am3d + "perspective").Long("fov") ?? 2700000) / 60000.0,
            Share = Ratio(flat?.Element(Am3d + "sz"), 1),
            Unit = Ratio(place?.Element(Am3d + "meterPerModelUnit"), 1),
            Before = Place(place?.Element(Am3d + "preTrans"), "d"),
            Scale = new((float)Ratio(scale?.Element(Am3d + "sx"), 1), (float)Ratio(scale?.Element(Am3d + "sy"), 1), (float)Ratio(scale?.Element(Am3d + "sz"), 1)),
            Turn = ((turn.Long("ax") ?? 0) / 60000.0, (turn.Long("ay") ?? 0) / 60000.0, (turn.Long("az") ?? 0) / 60000.0),
            After = Place(place?.Element(Am3d + "postTrans"), "d"),
            Frame = (width, height),
            Viewport = model.Element(Am3d + "objViewport").Long("viewportSz") ?? height,
            Window = model.Element(Am3d + "objViewport") == null,
            Ambient = ambient != null && ambient.Bool("enabled") != false ? Color(ambient) * (float)Ratio(ambient.Element(Am3d + "illuminance"), 0) : default,
            Lights = [.. model.Elements().Where(l => l.Name.LocalName is "ptLight" or "spotLight" or "dirLight" && l.Bool("enabled") != false).Take(8).Select(l => new ModelLight(
                l.Name.LocalName switch { "ptLight" => ModelLight.Way.Lamp, "spotLight" => ModelLight.Way.Spot, _ => ModelLight.Way.Straight },
                Color(l) * (float)Ratio(l.Element(Am3d + "intensity") ?? l.Element(Am3d + "illuminance"), 0), Place(l.Element(Am3d + "pos")),
                Place(l.Element(Am3d + "lookAt")), (float)((l.Long("spotAng") ?? 2700000) / 60000.0)))],
            Poster = poster != null ? ((int)(poster.Long("animId") ?? 0), (poster.Long("frame") ?? 0) / 100000.0) : null,
        };
    }

    /// <summary>Where the model's points stand before the camera, in meters.</summary>
    public Matrix4x4 Placing => Matrix4x4.CreateScale((float)Unit) * Matrix4x4.CreateTranslation(Before) * Matrix4x4.CreateScale(Scale) * Turning * Matrix4x4.CreateTranslation(After);

    Matrix4x4 Turning => Matrix4x4.CreateRotationX((float)(Turn.X * Math.PI / 180)) * Matrix4x4.CreateRotationY((float)(Turn.Y * Math.PI / 180)) * Matrix4x4.CreateRotationZ((float)(Turn.Z * Math.PI / 180));

    /// <summary>From meters to what lies across, down and away from the camera (away from it is negative).</summary>
    public Matrix4x4 Seeing
    {
        get
        {
            var back = Vector3.Normalize(Eye - LookAt is var v && v.LengthSquared() > 0 ? v : Vector3.UnitZ);
            var across = Vector3.Cross(Up, back) is var a && a.LengthSquared() > 1e-12f ? Vector3.Normalize(a) : Vector3.UnitX;
            var up = Vector3.Cross(back, across);
            return new(across.X, up.X, back.X, 0, across.Y, up.Y, back.Y, 0, across.Z, up.Z, back.Z, 0, -Vector3.Dot(across, Eye), -Vector3.Dot(up, Eye), -Vector3.Dot(back, Eye), 1);
        }
    }

    /// <summary>How far from the viewport's middle a point before the camera shows, in halves of the viewport.</summary>
    public (double X, double Y) Shown(Vector3 seen)
    {
        var reach = Field > 0 ? 1 / (Math.Tan(Field * Math.PI / 360) * Math.Max(1e-6, -seen.Z)) : 2 * Share;
        return (seen.X * reach, seen.Y * reach);
    }

    /// <summary>How much of the viewport the model takes around its middle, across and down: a frame of this size shows all of it.</summary>
    public (double Width, double Height) Room(IReadOnlyList<ModelFile.Part> parts)
    {
        var matrix = Placing * Seeing;
        var (x, y) = (0.0, 0.0);
        foreach (var point in parts.SelectMany(p => p.Points))
        {
            var (across, down) = Shown(Vector3.Transform(point, matrix));
            (x, y) = (Math.Max(x, Math.Abs(across)), Math.Max(y, Math.Abs(down)));
        }
        return (Math.Min(x, 1), Math.Min(y, 1));
    }

    /// <summary>
    /// The view PowerPoint gives a model it takes in: its middle in the middle, its longest side a meter long, and the camera as
    /// far away as a ball round it fills the angle of 45 degrees (measured with fifty models); three lamps and some light from all sides.
    /// </summary>
    public static ModelView New(IReadOnlyList<ModelFile.Part> parts)
    {
        var (low, high) = Bounds(parts);
        var size = high - low;
        var unit = 1 / Math.Max(1e-12, Math.Max(size.X, Math.Max(size.Y, size.Z)));
        return new ModelView
        {
            Unit = unit,
            Before = (low + high) / 2 * (float)-unit,
            Eye = new(0, 0, (float)(size.Length() * unit / 2 / Math.Sin(Math.PI / 8))),
            Ambient = new((float)(0.5 * 0.5)),
            Lights = [.. ModelMarkup.Lamps.Select(l => new ModelLight(ModelLight.Way.Lamp, l.Color * (float)l.Strength, new Vector3(l.X, l.Y, l.Z) / (float)EmuPerMeter, default, 0))],
        };
    }

    /// <summary>The view with a viewport so large that all of the model shows in a frame of this size.</summary>
    public ModelView Within(IReadOnlyList<ModelFile.Part> parts, double width, double height)
    {
        var (x, y) = Room(parts);
        return this with { Frame = (width, height), Viewport = Math.Min(width / Math.Max(x, 1e-3), height / Math.Max(y, 1e-3)), Window = false };
    }

    /// <summary>The view with the frame just round the model, however it is turned; it stays as it is where the frame is the viewport.</summary>
    public ModelView Around(IReadOnlyList<ModelFile.Part> parts)
    {
        if (Window)
            return this;
        var (x, y) = Room(parts);
        return this with { Frame = (Math.Max(1, Math.Round(x * Viewport)), Math.Max(1, Math.Round(y * Viewport))) };
    }

    /// <summary>The view with the frame as its viewport, which shows the same as before.</summary>
    public ModelView Windowed() => Window ? this : this with
    {
        Window = true,
        Viewport = Frame.Height,
        Field = Field > 0 ? 360 / Math.PI * Math.Atan(Math.Tan(Field * Math.PI / 360) * Frame.Height / Viewport) : 0,
        Share = Share * Viewport / Frame.Height,
    };

    public static (Vector3 Low, Vector3 High) Bounds(IReadOnlyList<ModelFile.Part> parts)
    {
        var points = parts.SelectMany(p => p.Points).ToList();
        return points.Count == 0 ? (new(-0.5f), new(0.5f)) : (points.Aggregate(Vector3.Min), points.Aggregate(Vector3.Max));
    }
}
