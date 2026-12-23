using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>ShadowFormat: the shadow something throws.</summary>
sealed class ShadowObject(VbaObject owner, LookPlaces places) : LookPart(owner, places)
{
    public static readonly VbaType Described = VbaType.Of<ShadowObject>("ShadowFormat", t =>
    {
        t.Property("Visible As MsoTriState", o => o.Tri(p => Effects(p).HasShadow), (o, value) =>
        {
            var on = Flag(value);
            o.Each(p => Effects(p).HasShadow = on);
        });
        t.Property("Type As MsoShadowType", o => o.Choice(p => Effects(p).HasShadow && Effects(p).ShadowNumber is > 0 and var number ? number : MixedChoice), (o, value) =>
        {
            var number = Whole(value, 1, EffectFormat.ShadowCount);
            o.Each(p => Effects(p).ShadowNumber = number);
        });
        t.Property("Style As MsoShadowStyle", o => o.Choice(p => Effects(p) is var effects && effects.IsOldShadow ? throw DrawingErrors.Bad() : effects.InnerShadow switch { true => 1, false => 2, _ => MixedChoice }), (o, value) =>
        {
            var inner = Whole(value, 1, 2) == 1;
            o.Each(p => Effects(p).InnerShadow = inner);
        });
        t.Property("ForeColor As ColorFormat", o => o.Fore, (o, value) => o.Fore.Take(value));
        t.Set("ForeColor As ColorFormat", (o, value) => o.Fore.Take(value));
        t.Property("Blur As Single", o => o.Number(p => Effects(p).Blur), (o, value) =>
        {
            var points = Within(value, 0, 1584);
            o.Each(p => Effects(p).Blur = points);
        });
        t.Property("OffsetX As Single", o => o.Number(p => Shift(Effects(p).Offset.X)), (o, value) => { var points = Within(value, -1584, 1584); o.Each(p => Effects(p).Offset = (points, Effects(p).Offset.Y)); });
        t.Property("OffsetY As Single", o => o.Number(p => Shift(Effects(p).Offset.Y)), (o, value) => { var points = Within(value, -1584, 1584); o.Each(p => Effects(p).Offset = (Effects(p).Offset.X, points)); });
        t.Method("IncrementOffsetX(Increment As Single)", (o, a) => { var points = a[0].ToDouble(); o.Each(p => Effects(p).Offset = (Effects(p).Offset.X + points, Effects(p).Offset.Y)); });
        t.Method("IncrementOffsetY(Increment As Single)", (o, a) => { var points = a[0].ToDouble(); o.Each(p => Effects(p).Offset = (Effects(p).Offset.X, Effects(p).Offset.Y + points)); });
        t.Property("Transparency As Single", o => o.Number(p => Effects(p).KnowsShadow ? Effects(p).ShadowTransparency : null), (o, value) =>
        {
            var part = Within(value, 0, 1);
            o.Each(p => Effects(p).ShadowTransparency = part);
        });
        t.Property("Size As Single", o => o.Number(p => Effects(p).ShadowSize), (o, value) =>
        {
            var percent = Within(value, 0, 200);
            o.Each(p => Effects(p).ShadowSize = percent);
        });
        t.Property("Obscured As MsoTriState", o => o.Tri(p => Effects(p).ShadowObscured), (o, value) =>
        {
            var on = Flag(value);
            o.Each(p => Effects(p).ShadowObscured = on);
        });
        t.Property("RotateWithShape As MsoTriState", o => o.Tri(p => Effects(p).ShadowTurns), (o, value) =>
        {
            var on = Flag(value);
            o.Each(p => Effects(p).ShadowTurns = on);
        });
        t.Inherits(Shared);
    });

    static EffectFormat Effects(FormatPlace place) => new(place);

    /// <summary>A shift that is nothing where an angle left a hair of it.</summary>
    static double Shift(double points) => Math.Abs(points) < 1e-6 ? 0 : points;

    ColorObject Fore => new(this, Places, p => Effects(p).ShadowColor);

    public override VbaType Type => Described;
}

/// <summary>GlowFormat: the light around something.</summary>
sealed class GlowObject(VbaObject owner, LookPlaces places) : LookPart(owner, places)
{
    public static readonly VbaType Described = VbaType.Of<GlowObject>("GlowFormat", t =>
    {
        t.Property("Radius As Single", o => o.Number(p => new EffectFormat(p).Glow), (o, value) =>
        {
            // 150 points are the most Office's pane lets one say.
            var points = Within(value, 0, 150);
            o.Each(p => new EffectFormat(p).Glow = points);
        });
        t.Get("Color As ColorFormat", o => new ColorObject(o, o.Places, p => new EffectFormat(p).GlowColor));
        t.Property("Transparency As Single", o => o.Number(p => new EffectFormat(p) is { HasGlow: true } glow ? glow.GlowTransparency : null), (o, value) =>
        {
            var part = Within(value, 0, 1);
            o.Each(p => new EffectFormat(p).GlowTransparency = part);
        });
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>SoftEdgeFormat: how far the edge of something fades.</summary>
sealed class SoftEdgeObject(VbaObject owner, LookPlaces places) : LookPart(owner, places)
{
    public static readonly VbaType Described = VbaType.Of<SoftEdgeObject>("SoftEdgeFormat", t =>
    {
        t.Property("Type As MsoSoftEdgeType", o => o.Choice(p => new EffectFormat(p).SoftEdgeNumber), (o, value) =>
        {
            var number = Whole(value, 0, EffectFormat.SoftEdgeCount);
            o.Each(p => new EffectFormat(p).SoftEdgeNumber = number);
        });
        t.Property("Radius As Single", o => o.Number(p => new EffectFormat(p).SoftEdge), (o, value) =>
        {
            var points = Within(value, 0, 100);
            o.Each(p => new EffectFormat(p).SoftEdge = points);
        });
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>ReflectionFormat: the mirror image beneath something.</summary>
sealed class ReflectionObject(VbaObject owner, LookPlaces places) : LookPart(owner, places)
{
    public static readonly VbaType Described = VbaType.Of<ReflectionObject>("ReflectionFormat", t =>
    {
        t.Property("Type As MsoReflectionType", o => o.Choice(p => new EffectFormat(p).ReflectionNumber), (o, value) =>
        {
            var number = Whole(value, 0, EffectFormat.ReflectionCount);
            o.Each(p => new EffectFormat(p).ReflectionNumber = number);
        });
        // The part of the image that is seen first, the part of the height it takes, its distance and its blur.
        foreach (var (name, attribute, unit, usual, told, most) in new (string, string, double, double, double?, double)[]
            { ("Transparency", "stA", 100000, 100000, null, 1), ("Size", "endPos", 1000, 100000, 100, 100), ("Offset", "dist", 12700, 0, null, 100), ("Blur", "blurRad", 12700, 0, 0, 100) })
        {
            var inverse = name == "Transparency";
            t.Property(name + " As Single", o => o.Number(p => new EffectFormat(p).ReflectionPart(attribute, usual) is { } value ? inverse ? 1 - value / unit : value / unit : told), (o, value) =>
            {
                var number = Within(value, 0, most);
                o.Each(p => new EffectFormat(p).SetReflectionPart(attribute, (inverse ? 1 - number : number) * unit));
            });
        }
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}
