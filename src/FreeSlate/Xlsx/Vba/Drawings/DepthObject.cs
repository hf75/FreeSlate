using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>ThreeDFormat: the depth, the edges, the camera and the light of something.</summary>
sealed class DepthObject(VbaObject owner, LookPlaces places) : LookPart(owner, places)
{
    public static readonly VbaType Described = VbaType.Of<DepthObject>("ThreeDFormat", t =>
    {
        t.Property("Visible As MsoTriState", o => o.Tri(p => Depth(p).Visible), (o, value) =>
        {
            var on = Flag(value);
            o.Each(p => Depth(p).Visible = on);
        });

        // The body.
        t.Property("Depth As Single", o => o.Number(p => Depth(p).Depth), (o, value) => { var points = Within(value, 0, 9600); o.Each(p => Depth(p).Depth = points); });
        t.Property("ContourWidth As Single", o => o.Number(p => Depth(p).Contour), (o, value) => { var points = Within(value, 0, 1584); o.Each(p => Depth(p).Contour = points); });
        t.Property("Z As Single", o => o.Number(p => Depth(p) is { Visible: true } depth ? depth.Above : null), (o, value) => { var points = Within(value, -4000, 4000); o.Each(p => Depth(p).Above = points); });
        t.Get("ExtrusionColor As ColorFormat", o => new ColorObject(o, o.Places, p => Depth(p).ExtrusionColor, MixedChoice));
        t.Get("ContourColor As ColorFormat", o => new ColorObject(o, o.Places, p => Depth(p).ContourColor, MixedChoice));
        t.Property("ExtrusionColorType As MsoExtrusionColorType", o => o.Choice(p => Depth(p).HasExtrusionColor ? 2 : 1), (o, value) =>
        {
            if (Whole(value, 1, 2) == 1)
                o.Each(p => Depth(p).DropExtrusionColor());
        });
        t.Property("PresetMaterial As MsoPresetMaterial", o => o.Choice(p => Depth(p) is { Visible: true } depth ? depth.Material : MixedChoice), (o, value) =>
        {
            var number = Whole(value, 1, DepthFormat.MaterialCount);
            o.Each(p => Depth(p).Material = number);
        });
        foreach (var top in new[] { true, false })
        {
            var name = top ? "BevelTop" : "BevelBottom";
            t.Property(name + "Type As MsoBevelType", o => o.Choice(p => Depth(p).Bevel(top)), (o, value) =>
            {
                var number = Whole(value, 1, DepthFormat.BevelCount);
                o.Each(p => Depth(p).SetBevel(top, number));
            });
            foreach (var wide in new[] { true, false })
            {
                t.Property(name + (wide ? "Inset" : "Depth") + " As Single", o => o.Number(p => Depth(p).BevelSize(top, wide)), (o, value) =>
                {
                    var points = Within(value, 0, 1584);
                    o.Each(p => Depth(p).SetBevelSize(top, wide, points));
                });
            }
        }

        // The camera.
        foreach (var (name, axis) in new[] { ("X", 0), ("Y", 1), ("Z", 2) })
        {
            t.Property($"Rotation{name} As Single", o => o.Number(p => Turned(p, axis)), (o, value) => { var angle = value.ToDouble(); o.Each(p => Turn(p, axis, angle)); });
            t.Method($"IncrementRotation{name}(Increment As Single)", (o, a) => { var angle = a[0].ToDouble(); o.Each(p => Turn(p, axis, Turned(p, axis) + angle)); });
        }
        t.Method("IncrementRotationHorizontal(Increment As Single)", (o, a) => { var angle = a[0].ToDouble(); o.Each(p => Depth(p).TurnOnSheet(angle, 0)); });
        t.Method("IncrementRotationVertical(Increment As Single)", (o, a) => { var angle = a[0].ToDouble(); o.Each(p => Depth(p).TurnOnSheet(0, angle)); });
        t.Method("ResetRotation", o => o.Each(p => Depth(p).Rotation = default));
        t.Property("Perspective As MsoTriState", o => o.Tri(p => Depth(p) is { Visible: true } depth ? depth.Perspective : null), (o, value) =>
        {
            var on = Flag(value);
            o.Each(p => Depth(p).Perspective = on);
        });
        t.Property("FieldOfView As Single", o => o.Number(p => Depth(p).FieldOfView), (o, value) => { var angle = Within(value, 0, 180); o.Each(p => Depth(p).FieldOfView = angle); });
        t.Get("PresetCamera As MsoPresetCamera", o => o.Choice(p => Depth(p) is { Visible: true } depth ? depth.CameraNumber : MixedChoice));
        t.Method("SetPresetCamera(PresetCamera As MsoPresetCamera)", (o, a) => { var number = Whole(a[0], 1, DepthFormat.CameraCount); o.Each(p => Depth(p).CameraNumber = number); });
        t.Get("PresetExtrusionDirection As MsoPresetExtrusionDirection", o => o.Choice(p => Depth(p) is { Visible: true, Direction: { } way } ? way : MixedChoice));
        t.Method("SetExtrusionDirection(PresetExtrusionDirection As MsoPresetExtrusionDirection)", (o, a) => { var number = Whole(a[0], 1, DepthFormat.DirectionCount); o.Each(p => Depth(p).Direction = number); });

        // The light.
        t.Property("PresetLighting As MsoLightRigType", o => o.Choice(p => Depth(p) is { Visible: true } depth ? depth.LightNumber : MixedChoice), (o, value) =>
        {
            var number = Whole(value, 1, DepthFormat.LightCount);
            o.Each(p => Depth(p).LightNumber = number);
        });
        t.Property("LightAngle As Single", o => o.Number(p => Depth(p).LightAngle), (o, value) => { var angle = value.ToDouble(); o.Each(p => Depth(p).LightAngle = angle); });
        t.Property("PresetLightingDirection As MsoPresetLightingDirection", o => o.Choice(p => Depth(p) is { Visible: true, LightDirection: { } way } ? way : MixedChoice), (o, value) =>
        {
            var number = Whole(value, 1, 9);
            o.Each(p => Depth(p).LightDirection = number);
        });
        t.Property("PresetLightingSoftness As MsoPresetLightingSoftness", o => o.Choice(p => Depth(p) is { Visible: true, LightSoftness: { } way } ? way : MixedChoice), (o, value) =>
        {
            var number = Whole(value, 1, 3);
            o.Each(p => Depth(p).LightSoftness = number);
        });

        // Excel forgets which of the presets was taken (measured).
        t.Get("PresetThreeDFormat As MsoPresetThreeDFormat", _ => MixedChoice);
        t.Method("SetThreeDFormat(PresetThreeDFormat As MsoPresetThreeDFormat)", (o, a) => { var number = Whole(a[0], 1, DepthFormat.PresetCount); o.Each(p => Depth(p).SetPreset(number)); });
        t.Kept("ProjectText As MsoTriState", -1);
        t.Inherits(Shared);
    });

    static DepthFormat Depth(FormatPlace place) => new(place);

    static double Turned(FormatPlace place, int axis) => Depth(place).Rotation is var (x, y, z) ? axis switch { 0 => x, 1 => y, _ => z } : 0;

    static void Turn(FormatPlace place, int axis, double angle)
    {
        var (x, y, z) = Depth(place).Rotation;
        Depth(place).Rotation = axis switch { 0 => (angle, y, z), 1 => (x, angle, z), _ => (x, y, angle) };
    }

    public override VbaType Type => Described;
}
