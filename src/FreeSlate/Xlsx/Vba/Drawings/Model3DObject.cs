using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// How the 3D models among shapes stand (Shape.Model3D): their turn, their camera and whether their frames follow them, as
/// macros ask and set them. What several do not have in common has no value (measured: vbaexcel3/39-models).
/// </summary>
sealed class Model3DObject(ShapeSet shapes) : SheetPart(shapes.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<Model3DObject>("Model3DFormat", t =>
    {
        t.Property("RotationX As Single", o => o.Common(p => p.RotationX), (o, value) => o.Turn(p => p with { RotationX = Turned(value) }));
        t.Property("RotationY As Single", o => o.Common(p => p.RotationY), (o, value) => o.Turn(p => p with { RotationY = Turned(value) }));
        t.Property("RotationZ As Single", o => o.Common(p => p.RotationZ), (o, value) => o.Turn(p => p with { RotationZ = Turned(value) }));
        foreach (var axis in "XYZ")
            t.Method($"IncrementRotation{axis}(Increment As Single)", (o, a) => o.Turn(p => p.Turned(axis, Turned(a[0]))));
        t.Property("CameraPositionX As Single", o => o.Common(p => p.Camera.X), (o, value) => o.See(p => p with { Camera = p.Camera with { X = value.ToDouble() } }));
        t.Property("CameraPositionY As Single", o => o.Common(p => p.Camera.Y), (o, value) => o.See(p => p with { Camera = p.Camera with { Y = value.ToDouble() } }));
        t.Property("CameraPositionZ As Single", o => o.Common(p => p.Camera.Z), (o, value) => o.See(p => p with { Camera = p.Camera with { Z = value.ToDouble() } }));
        t.Property("LookAtPointX As Single", o => o.Common(p => p.LookAt.X), (o, value) => o.See(p => p with { LookAt = p.LookAt with { X = value.ToDouble() } }));
        t.Property("LookAtPointY As Single", o => o.Common(p => p.LookAt.Y), (o, value) => o.See(p => p with { LookAt = p.LookAt with { Y = value.ToDouble() } }));
        t.Property("LookAtPointZ As Single", o => o.Common(p => p.LookAt.Z), (o, value) => o.See(p => p with { LookAt = p.LookAt with { Z = value.ToDouble() } }));
        t.Property("FieldOfView As Single", o => o.Common(p => p.FieldOfView), (o, value) =>
            o.See(value.ToDouble() is >= 0 and < 180 and var field ? p => p with { FieldOfView = field } : throw DrawingErrors.Failed()));
        t.Property("AutoFit As MsoTriState", o => o.Poses is [var first, .. var others] && others.TrueForAll(p => p.AutoFit == first.AutoFit) ? first.AutoFit ? -1 : 0 : -2, (o, value) =>
            o.See(LookPart.Flag(value) is var fits ? p => p with { AutoFit = fits } : p => p));
        t.Method("ResetModel([ResetSize As Boolean = False])", (o, a) => o.Each(model =>
        {
            model.Model3D!.Reset(a.Flag(0, false));
            model.KeepsRatio = true;
        }));
        t.Inherits(Shared);
    });

    /// <summary>The value Excel gives for what differs.</summary>
    const float Mixed = int.MinValue;

    static double Turned(VbaValue value) => value.ToDouble() is var degrees && double.IsFinite(degrees) && Math.Abs(degrees) <= 1e6 ? degrees : throw DrawingErrors.Bad();

    IReadOnlyList<SheetDrawing> Models => shapes.Drawings is { Count: > 0 } all && all.All(d => d.Kind == DrawingKind.Model3D) ? all : throw DrawingErrors.Bad();

    List<ModelPose> Poses => [.. Models.Select(d => d.Model3D!.Pose)];

    float Common(Func<ModelPose, double> part) => Poses.ConvertAll(p => (float)part(p)) is [var first, .. var others] && others.TrueForAll(v => v == first) ? first : Mixed;

    /// <summary>Has the models seen otherwise: a frame keeps its proportions as long as it follows its model.</summary>
    void See(Func<ModelPose, ModelPose> change) => Each(model =>
    {
        model.Model3D!.Pose = change(model.Model3D.Pose);
        model.KeepsRatio = model.Model3D.Pose.AutoFit;
    });

    void Turn(Func<ModelPose, ModelPose> change) => Each(model =>
    {
        var pose = model.Model3D!.Pose;
        if (Excel.UnseenModels.Remove((model.Home, model.Number)) && pose.AutoFit)
            model.Stand(m => m.SetWithin(change(pose)));
        else
            model.Model3D.Pose = change(pose);
        model.KeepsRatio = pose.AutoFit;
    });

    void Each(Action<SheetDrawing> change)
    {
        try
        {
            foreach (var model in Models)
                change(model);
        }
        catch (InvalidOperationException)
        {
            // The sheet is protected (measured).
            throw DrawingErrors.Bad();
        }
    }

    public override VbaType Type => Described;

    public override VbaObject? Parent => shapes;
}
