using System.Numerics;
using System.Xml.Linq;
using FreeSlate.Drawing;

namespace FreeSlate.Models;

/// <summary>
/// A model as a document holds it, and what becomes of its frame when it is turned or its camera moved: as Excel does it
/// (measured; PowerPoint and Word differ only in how large a new model is and in the first turn after that).
/// </summary>
sealed class StandingModel
{
    readonly ModelFile file;
    readonly IReadOnlyList<ModelFile.Part> parts;

    /// <summary>All the places it takes while it moves.</summary>
    readonly IReadOnlyList<ModelFile.Part> whole;

    StandingModel(ModelFile file, ModelView view)
    {
        (this.file, View) = (file, view);
        var moment = view.Poster is var (animation, share) && file.Animations > 0 ? (Animation: Math.Min(animation, file.Animations - 1), Share: share) : ((int Animation, double Share)?)null;
        parts = moment is { } at ? file.Parts(at.Animation, at.Share * file.Length(at.Animation)) : file.Parts();
        whole = parts;
        if (moment is not { } moves)
            return;
        // What moves keeps within its frame: as many moments as a second or two of it take at most.
        var steps = (int)Math.Clamp(2_000_000L / Math.Max(1, parts.Sum(p => (long)p.Points.Length)), 4, 24);
        whole = [.. Enumerable.Range(0, steps + 1).SelectMany(i => file.Parts(moves.Animation, (double)i / steps * file.Length(moves.Animation)))];
    }

    /// <summary>A model that is taken into a document.</summary>
    /// <param name="viewport">How large it would be if it filled its room, in EMU: each program has its own.</param>
    /// <param name="width">The frame's width in EMU, if one is wanted.</param>
    /// <exception cref="ArgumentException">The bytes are no model file, or have nothing to see.</exception>
    public static StandingModel New(byte[] bytes, double viewport, double? width = null, double? height = null)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        ModelFile file;
        try
        {
            file = ModelFile.Read(bytes);
        }
        catch (InvalidDataException e)
        {
            throw new ArgumentException("The bytes are no 3D model a document takes: a binary glTF 2.0 file (.glb).", nameof(bytes), e);
        }
        var model = new StandingModel(file, new ModelView { Poster = file.Animations > 0 ? (0, 0) : null });
        if (!model.parts.Any(p => p.Corners.Length > 0))
            throw new ArgumentException("There is nothing to see in the 3D model.", nameof(bytes));
        model.View = (ModelView.New(model.whole) with { Poster = model.View.Poster, Viewport = viewport }).Around(model.whole);
        if (width != null || height != null)
            model.View = model.View.Within(model.whole, width ?? model.View.Frame.Width, height ?? model.View.Frame.Height);
        return model;
    }

    /// <summary>A model that stands in a document; null where its file cannot be read.</summary>
    /// <param name="markup">What the document says of it (am3d:model3d).</param>
    public static StandingModel? Read(byte[] bytes, XElement markup, double width, double height)
    {
        try
        {
            return new(ModelFile.Read(bytes), ModelView.Of(markup, (long)width, (long)height, new ColorContext(Theme.WordDefault(), new Dictionary<string, string>())));
        }
        catch (InvalidDataException)
        {
            return null;
        }
    }

    public ModelView View { get; private set; }

    /// <summary>How long the animation runs that begins with the document, in milliseconds; null for a model that does not move.</summary>
    public long? Length => file.Animations > 0 ? (long)Math.Round(file.Length(0) * 1000) : null;

    public ModelPose Pose => new()
    {
        RotationX = Whole(View.Turn.X),
        RotationY = Whole(View.Turn.Y),
        RotationZ = Whole(View.Turn.Z),
        Camera = (View.Eye.X, View.Eye.Y, View.Eye.Z),
        LookAt = (View.LookAt.X, View.LookAt.Y, View.LookAt.Z),
        FieldOfView = View.Field,
        AutoFit = !View.Window,
    };

    /// <summary>Has the model stand as wanted; the frame goes with it as long as the camera stays where it is.</summary>
    public void Set(ModelPose pose)
    {
        ArgumentNullException.ThrowIfNull(pose);
        double[] all = [pose.RotationX, pose.RotationY, pose.RotationZ, pose.Camera.X, pose.Camera.Y, pose.Camera.Z, pose.LookAt.X, pose.LookAt.Y, pose.LookAt.Z, pose.FieldOfView];
        if (!all.All(double.IsFinite) || pose.FieldOfView is < 0 or >= 180 || all.Skip(3).Take(6).Any(v => Math.Abs(v) > 1e6))
            throw new ArgumentOutOfRangeException(nameof(pose), "A model's angles and places are numbers, and its camera sees less than 180 degrees.");
        if (pose.Camera == pose.LookAt)
            throw new ArgumentException("The camera has to stand somewhere else than where it looks.", nameof(pose));
        var now = Pose;
        var moved = pose.Camera != now.Camera || pose.LookAt != now.LookAt || pose.FieldOfView != now.FieldOfView;
        if (pose.AutoFit && !now.AutoFit && !moved)
            View = First(View.Turn);
        else if (moved || !pose.AutoFit)
        {
            var window = View.Windowed();
            static Vector3 Place((double X, double Y, double Z) at) => new((float)at.X, (float)at.Y, (float)at.Z);
            View = window with
            {
                Eye = pose.Camera != now.Camera ? Place(pose.Camera) : window.Eye,
                LookAt = pose.LookAt != now.LookAt ? Place(pose.LookAt) : window.LookAt,
                Field = pose.FieldOfView != now.FieldOfView ? pose.FieldOfView : window.Field,
            };
        }
        var turn = (Whole(pose.RotationX), Whole(pose.RotationY), Whole(pose.RotationZ));
        if (turn != (now.RotationX, now.RotationY, now.RotationZ))
            View = (View with { Turn = turn }).Around(whole);
    }

    /// <summary>Gives the frame a size in EMU, the model in it as large as it can be; with one of both the other goes with it.</summary>
    public void Size(double? width, double? height)
    {
        var (was, high) = View.Frame;
        var (wide, tall) = (width ?? (height is { } h ? was * h / high : was), height ?? (width is { } w ? high * w / was : high));
        if (wide <= 0 || tall <= 0 || !double.IsFinite(wide) || !double.IsFinite(tall))
            throw new ArgumentOutOfRangeException(nameof(width), "A model's frame has some size.");
        View = View.Window ? View with { Frame = (wide, tall), Viewport = tall }
            : Math.Abs(wide / was / (tall / high) - 1) < 0.005 ? View with { Frame = (wide, tall), Viewport = View.Viewport * wide / was }
            : View.Within(whole, wide, tall);
    }

    /// <summary>Turns the model as large as it fits into the frame it has.</summary>
    public void SetWithin(ModelPose pose)
    {
        var (width, height) = View.Frame;
        Set(pose);
        if (!View.Window)
            View = View.Within(whole, width, height).Around(whole);
    }

    /// <summary>Puts the model and its camera back as they were when it was new.</summary>
    /// <param name="viewport">How large a new one is in the document's program, where its size is to be put back too.</param>
    public void Reset(double? viewport = null)
    {
        var first = First(default);
        View = viewport != null || !View.Window ? (first with { Viewport = viewport ?? View.Viewport }).Around(whole) : first;
    }

    /// <summary>The model before the camera of a new one, in a frame whose corners are as far from each other as they were.</summary>
    ModelView First((double X, double Y, double Z) turn)
    {
        var first = ModelView.New(whole) with { Poster = View.Poster, Ambient = View.Ambient, Lights = View.Lights, Turn = turn };
        var ((x, y), (width, height)) = (first.Room(whole), View.Frame);
        return (first with { Viewport = Math.Sqrt((width * width + height * height) / Math.Max(1e-6, x * x + y * y)) }).Around(whole);
    }

    /// <summary>The model's picture (PNG), two points of it to each of the page's.</summary>
    public byte[] Picture()
    {
        var (width, height) = ModelMarkup.Points(View.Frame);
        return Metafiles.Png.Encode(width, height, ModelRenderer.Draw(parts, View, width, height));
    }

    /// <summary>A picture (PNG) of so many pixels with all of the model in it, or with what the pose's camera sees.</summary>
    public byte[] Drawn(int width, int height, ModelPose? pose)
    {
        View = View.Within(whole, width, height);
        if (pose != null)
        {
            Set(pose);
            if (!View.Window)
                View = View.Within(whole, width, height);
        }
        return Metafiles.Png.Encode(width, height, ModelRenderer.Draw(parts, View, width, height));
    }

    static double Whole(double degrees) => Math.Round(degrees * 60000) / 60000 is var d && d - 360 * Math.Floor(d / 360) is var within && within >= 360 ? 0 : within;

    /// <summary>The turns about x, y and z (one after the other about axes that stay) that have a model turned further about an axis of its own.</summary>
    public static (double X, double Y, double Z) Further((double X, double Y, double Z) turn, char axis, double degrees)
    {
        if (!double.IsFinite(degrees))
            throw new ArgumentOutOfRangeException(nameof(degrees), "A model is turned by a number of degrees.");
        const double Degree = Math.PI / 180;
        static double[,] About(int axis, double degrees)
        {
            var (sin, cos) = Math.SinCos(degrees * Degree);
            var (a, b) = ((axis + 1) % 3, (axis + 2) % 3);
            var result = new double[3, 3];
            (result[axis, axis], result[a, a], result[b, b], result[b, a], result[a, b]) = (1, cos, cos, sin, -sin);
            return result;
        }
        static double[,] Times(double[,] a, double[,] b)
        {
            var result = new double[3, 3];
            for (var i = 0; i < 9; i++)
                result[i / 3, i % 3] = a[i / 3, 0] * b[0, i % 3] + a[i / 3, 1] * b[1, i % 3] + a[i / 3, 2] * b[2, i % 3];
            return result;
        }
        var by = axis switch { 'X' or 'x' => 0, 'Y' or 'y' => 1, 'Z' or 'z' => 2, _ => throw new ArgumentOutOfRangeException(nameof(axis), axis, "A model is turned about X, Y or Z.") };
        var all = Times(Times(Times(About(2, turn.Z), About(1, turn.Y)), About(0, turn.X)), About(by, degrees));
        // Z·Y·X: the last row tells y and x, the first column z.
        var y = Math.Asin(Math.Clamp(-all[2, 0], -1, 1));
        var (x, z) = Math.Abs(all[2, 0]) < 0.9999999 ? (Math.Atan2(all[2, 1], all[2, 2]), Math.Atan2(all[1, 0], all[0, 0])) : (Math.Atan2(-all[1, 2], all[1, 1]), 0);
        return (Whole(x / Degree), Whole(y / Degree), Whole(z / Degree));
    }
}
