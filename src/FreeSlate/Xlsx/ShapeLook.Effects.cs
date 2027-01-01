using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

/// <summary>How a line is made up of thin and thick ones.</summary>
public enum LineCompound
{
    Single,
    Double,
    ThinThick,
    ThickThin,
    Triple,
}

/// <summary>What a line begins or ends with.</summary>
public enum LineHeadKind
{
    None,
    Triangle,
    /// <summary>Two strokes that are not filled.</summary>
    Open,
    /// <summary>A triangle with a notch.</summary>
    Stealth,
    Diamond,
    Oval,
}

/// <summary>What a line begins or ends with, and how wide and long it is: 1 small, 2 as usual, 3 large, each in widths of the line.</summary>
public sealed record LineHead(LineHeadKind Kind, int Width = 2, int Length = 2);

/// <summary>A shadow a shape throws, or with <see cref="Inner"/> one that falls into it (ECMA-376 Part 1, 20.1.8.45 and 20.1.8.40); lengths in points.</summary>
public sealed record ShapeShadow
{
    public StyleColor Color { get; init; } = StyleColor.FromRgb(0);

    /// <summary>How far one sees through it, from 0 (not at all) to 1.</summary>
    public double Transparency { get; init; } = 0.6;

    /// <summary>How far its edge is blurred.</summary>
    public double Blur { get; init; } = 4;

    /// <summary>How far it lies from what throws it.</summary>
    public double Distance { get; init; } = 3;

    /// <summary>In which direction it lies, in degrees clockwise from the right: 45 to the right and below.</summary>
    public double Direction { get; init; } = 45;

    /// <summary>How large it is beside what throws it: 1 as large. Those that fall into a shape have no size.</summary>
    public double Size { get; init; } = 1;

    /// <summary>Whether it falls into the shape, as if this were cut out.</summary>
    public bool Inner { get; init; }

    /// <summary>Whether it turns with the shape.</summary>
    public bool Turns { get; init; }
}

/// <summary>A glow around a shape: its color, how far it reaches in points, and how far one sees through it, from 0 to 1.</summary>
public sealed record ShapeGlow(StyleColor Color, double Radius, double Transparency = 0.6);

/// <summary>A reflection beneath a shape: how much of the shape is mirrored (1 for all of it), how far one sees through it where it begins, how far beneath the shape it lies and how far it is blurred, in points.</summary>
public sealed record ShapeReflection(double Size = 0.35, double Transparency = 0.48, double Distance = 0, double Blur = 0.5);

// The effects of a shape and what its line is like beside color and width (catalog: effects.shadow, effects.glow, effects.softEdge, effects.reflection, lines.compound, lines.arrowheads).
public sealed partial class ShapeLook
{
    static readonly string[] Compounds = ["sng", "dbl", "thinThick", "thickThin", "tri"], Heads = ["none", "triangle", "arrow", "stealth", "diamond", "oval"], Sizes = ["sm", "med", "lg"], Shadows = ["outerShdw", "innerShdw", "prstShdw"];

    /// <summary>The place the look is said at, with what the style beside it gives.</summary>
    FormatPlace Place => Home?.Invoke() is var (book, part) ? new StyledPlace(book, part, () => Properties, () => Made, change, pieces, name => owner()?.Elements().FirstOrDefault(e => e.Name.LocalName == "style")?.Element(A + name))
        : throw new InvalidOperationException("This piece has no effects.");

    /// <summary>A place whose style is beside the properties.</summary>
    sealed class StyledPlace(IDrawingHome home, string part, Func<XElement?> properties, Func<XElement> made, Action<Action> change, string[] pieces, Func<string, XElement?> reference) : FormatPlace(home, properties, made, change, pieces)
    {
        public override string? PicturePart => part;

        public override bool IsText => Order == Dml.LetterOrder;

        public override XElement? Reference(string name) => reference(name);
    }

    // ---- The line

    /// <summary>How the line is made up of thin and thick ones.</summary>
    public LineCompound LineCompound
    {
        get => (LineCompound)Math.Max(0, Array.IndexOf(Compounds, (string?)Line?.Attribute("cmpd")));
        set => change(() => Stroke(seen: true).SetAttributeValue("cmpd", value == LineCompound.Single ? null : Compounds[(int)value]));
    }

    LineHead Head(string end) => Line?.Element(A + end) is not { } head ? new LineHead(LineHeadKind.None)
        : new LineHead((LineHeadKind)Math.Max(0, Array.IndexOf(Heads, (string?)head.Attribute("type"))), Size(head, "w"), Size(head, "len"));

    static int Size(XElement head, string name) => Array.IndexOf(Sizes, (string?)head.Attribute(name)) is >= 0 and var at ? at + 1 : 2;

    void SetHead(string end, LineHead value)
    {
        ArgumentNullException.ThrowIfNull(value);
        if (value.Width is < 1 or > 3 || value.Length is < 1 or > 3 || !Enum.IsDefined(value.Kind))
            throw new ArgumentOutOfRangeException(nameof(value), value, "The end of a line is 1 (small) to 3 (large) wide and long.");
        change(() =>
        {
            var line = Stroke(seen: true);
            line.Elements(A + end).Remove();
            if (value.Kind != LineHeadKind.None)
                Dml.Put(line, new XElement(A + end, new XAttribute("type", Heads[(int)value.Kind]), new XAttribute("w", Sizes[value.Width - 1]), new XAttribute("len", Sizes[value.Length - 1])), Dml.LineOrder);
        });
    }

    /// <summary>What a line begins with; closed shapes do not show it.</summary>
    public LineHead LineBegin { get => Head("headEnd"); set => SetHead("headEnd", value); }

    /// <summary>What a line ends with.</summary>
    public LineHead LineEnd { get => Head("tailEnd"); set => SetHead("tailEnd", value); }

    // ---- Effects

    /// <summary>The effects seen: those said, or those the style gives.</summary>
    XElement? Seen => Properties?.Element(A + "effectLst") ?? (Properties?.Element(A + "effectDag") == null && Home != null ? Place.StyledEffects : null);

    /// <summary>Puts an effect in the place of those of the same kind; what the style gives is written out first.</summary>
    void Affect(string[] kinds, XElement? made) => change(() =>
    {
        var (properties, styled) = (Made, Place.StyledEffects);
        var list = properties.Element(A + "effectLst");
        if (list == null)
        {
            if (made == null && (styled == null || !styled.Elements().Any(e => kinds.Contains(e.Name.LocalName))))
                return;
            properties.Elements(A + "effectDag").Remove();
            list = Dml.Put(properties, styled != null ? new XElement(styled) : new XElement(A + "effectLst"), pieces);
        }
        list.Elements().Where(e => kinds.Contains(e.Name.LocalName)).Remove();
        if (made != null)
            Dml.Put(list, made, Dml.EffectOrder);
        // An empty list says that there are none where the style gives some.
        if (!list.HasElements && styled == null)
            list.Remove();
    });

    static XElement Colored(StyleColor color, double transparency)
    {
        if (!(transparency is >= 0 and <= 1))
            throw new ArgumentOutOfRangeException(nameof(transparency), transparency, "One sees through an effect by 0 to 1.");
        var made = ShapeColors.Color(color);
        if (transparency > 0)
            made.Add(new XElement(A + "alpha", new XAttribute("val", Dml.Text((1 - transparency) * 100000))));
        return made;
    }

    static double Seethrough(XElement? effect) => Math.Clamp(1 - Dml.Number(Dml.Color(effect)?.Element(A + "alpha"), "val", 100000) / 100000, 0, 1);

    static StyleColor ColorOf(XElement? effect) => effect != null && Dml.Color(effect) is { } color ? ShapeColors.Read(new XElement("color", color)) ?? StyleColor.FromRgb(0) : StyleColor.FromRgb(0);

    static XAttribute Length(string name, double points)
    {
        // 169 points is what the dialogs of Office let a blur and a distance be; files hold more.
        if (!(points is >= 0 and <= 2147))
            throw new ArgumentOutOfRangeException(name, points, "An effect reaches 0 to 2147 points.");
        return new XAttribute(name, Dml.Text(points * 12700));
    }

    /// <summary>The shadow of the object, of its own or of its style; null for none.</summary>
    public ShapeShadow? Shadow
    {
        get
        {
            if (Seen?.Elements().FirstOrDefault(e => Shadows.Contains(e.Name.LocalName)) is not { } shadow)
                return null;
            return new ShapeShadow
            {
                Color = ColorOf(shadow), Transparency = Seethrough(shadow), Blur = Dml.Number(shadow, "blurRad", 0) / 12700, Distance = Dml.Number(shadow, "dist", 0) / 12700, Direction = Dml.Number(shadow, "dir", 0) / 60000,
                Size = Dml.Number(shadow, "sx", 100000) / 100000, Inner = shadow.Name.LocalName == "innerShdw", Turns = shadow.Name.LocalName == "outerShdw" && (string?)shadow.Attribute("rotWithShape") is not ("0" or "false"),
            };
        }
        set
        {
            if (value is not { } shadow)
            {
                Affect(Shadows, null);
                return;
            }
            if (!(shadow.Size is >= 0 and <= 2) || !double.IsFinite(shadow.Direction))
                throw new ArgumentOutOfRangeException(nameof(value), value, "A shadow is up to twice as large as what throws it.");
            var made = new XElement(A + (shadow.Inner ? "innerShdw" : "outerShdw"), Length("blurRad", shadow.Blur), Length("dist", shadow.Distance), new XAttribute("dir", Dml.Text((shadow.Direction % 360 + 360) % 360 * 60000)));
            if (!shadow.Inner)
            {
                if (shadow.Size != 1)
                    made.Add(new XAttribute("sx", Dml.Text(shadow.Size * 100000)), new XAttribute("sy", Dml.Text(shadow.Size * 100000)));
                made.Add(new XAttribute("algn", shadow.Size == 1 ? "tl" : "ctr"));
                if (!shadow.Turns)
                    made.Add(new XAttribute("rotWithShape", "0"));
            }
            made.Add(Colored(shadow.Color, shadow.Transparency));
            Affect(Shadows, made);
        }
    }

    /// <summary>Gives the object one of the shadows that have numbers (MsoShadowType): 21 to 29 fall outside of it, 30 to 38 into it, 39 to 43 onto the ground, as the galleries of Office offer them; 1 to 20 are those of Office 97.</summary>
    public void SetShadow(int number)
    {
        if (number < 1 || number > EffectFormat.ShadowCount)
            throw new ArgumentOutOfRangeException(nameof(number), number, $"The shadows have numbers from 1 to {EffectFormat.ShadowCount}.");
        new EffectFormat(Place).ShadowNumber = number;
    }

    /// <summary>The number of the shadow (see <see cref="SetShadow"/>); 0 where it has none, or there is no shadow.</summary>
    public int ShadowNumber => Seen?.Elements().Any(e => Shadows.Contains(e.Name.LocalName)) == true ? new EffectFormat(Place).ShadowNumber : 0;

    /// <summary>The glow around the object; null for none.</summary>
    public ShapeGlow? Glow
    {
        get => Seen?.Element(A + "glow") is { } glow ? new ShapeGlow(ColorOf(glow), Dml.Number(glow, "rad", 0) / 12700, Seethrough(glow)) : null;
        set => Affect(["glow"], value is { Radius: not 0 } glow ? new XElement(A + "glow", Length("rad", glow.Radius), Colored(glow.Color, glow.Transparency)) : null);
    }

    /// <summary>How far the edge of the object fades out, in points; 0 for not at all.</summary>
    public double SoftEdge
    {
        get => Dml.Number(Seen?.Element(A + "softEdge"), "rad", 0) / 12700;
        set => Affect(["softEdge"], value == 0 ? null : new XElement(A + "softEdge", Length("rad", value)));
    }

    /// <summary>The reflection beneath the object; null for none.</summary>
    public ShapeReflection? Reflection
    {
        get => Seen?.Element(A + "reflection") is { } mirror
            ? new ShapeReflection(Dml.Number(mirror, "endPos", 100000) / 100000, 1 - Dml.Number(mirror, "stA", 100000) / 100000, Dml.Number(mirror, "dist", 0) / 12700, Dml.Number(mirror, "blurRad", 0) / 12700) : null;
        set
        {
            if (value != null && !(value.Size is >= 0 and <= 1 && value.Transparency is >= 0 and <= 1))
                throw new ArgumentOutOfRangeException(nameof(value), value, "A reflection shows 0 to 1 of the object, and one sees through it by 0 to 1.");
            Affect(["reflection"], value is not { } mirror ? null : new XElement(A + "reflection", Length("blurRad", mirror.Blur), new XAttribute("stA", Dml.Text((1 - mirror.Transparency) * 100000)), new XAttribute("endA", "300"),
                new XAttribute("endPos", Dml.Text(mirror.Size * 100000)), mirror.Distance > 0 ? Length("dist", mirror.Distance) : null, new XAttribute("dir", "5400000"), new XAttribute("sy", "-100000"), new XAttribute("algn", "bl"),
                new XAttribute("rotWithShape", "0")));
        }
    }

    /// <summary>Gives the object one of the nine reflections that have numbers (MsoReflectionType), as the galleries of Office offer them: tight, half and full ones, each touching the object, 4 and 8 points beneath it.</summary>
    public void SetReflection(int number)
    {
        if (number < 1 || number > EffectFormat.ReflectionCount)
            throw new ArgumentOutOfRangeException(nameof(number), number, $"The reflections have numbers from 1 to {EffectFormat.ReflectionCount}.");
        new EffectFormat(Place).ReflectionNumber = number;
    }
}
