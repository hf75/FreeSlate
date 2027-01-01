using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Shapes;

/// <summary>Shadow, glow, soft edge and reflection at a place. What was measured of Excel stands in questions/vba/vbaexcel3/03-effects.</summary>
sealed class EffectFormat(FormatPlace place)
{
    static readonly XNamespace A = Dml.A;
    const string HiddenEffects = "{AF507438-7753-43E0-B8FC-AC1667EBCBE1}";

    /// <summary>
    /// The shadows that have numbers (MsoShadowType), from 1 on, as Excel writes them: the element with its attributes and how much of the black is seen. The first twenty are those of Office 97.
    /// </summary>
    static readonly string[] Shadows =
    [
        "prstShdw prst=shdw1 dist=107763 dir=13500000 50000",
        "prstShdw prst=shdw2 dist=107763 dir=18900000 50000",
        "prstShdw prst=shdw3 50000",
        "prstShdw prst=shdw4 50000",
        "prstShdw prst=shdw5 dist=107763 dir=8100000 50000",
        "prstShdw prst=shdw6 dist=107763 dir=2700000 50000",
        "prstShdw prst=shdw7 50000",
        "prstShdw prst=shdw8 50000",
        "prstShdw prst=shdw9 dist=107763 dir=13500000 50000",
        "prstShdw prst=shdw10 dist=107763 dir=13500000 50000",
        "prstShdw prst=shdw11 50000",
        "prstShdw prst=shdw12 50000",
        "prstShdw prst=shdw13 dist=53882 dir=13500000 50000",
        "prstShdw prst=shdw14 dist=35921 dir=2700000 50000",
        "prstShdw prst=shdw15 50000",
        "prstShdw prst=shdw16 50000",
        "prstShdw prst=shdw17 dist=17961 dir=2700000 50000",
        "prstShdw prst=shdw18 dist=17961 dir=13500000 50000",
        "prstShdw prst=shdw19 50000",
        "prstShdw prst=shdw20 50000",
        "outerShdw blurRad=50800 dist=38100 dir=2700000 algn=tl 40000",
        "outerShdw blurRad=50800 dist=38100 dir=5400000 algn=t 40000",
        "outerShdw blurRad=50800 dist=38100 dir=8100000 algn=tr 40000",
        "outerShdw blurRad=50800 dist=38100 algn=l 40000",
        "outerShdw blurRad=63500 sx=102000 sy=102000 algn=ctr 40000",
        "outerShdw blurRad=50800 dist=38100 dir=10800000 algn=r 40000",
        "outerShdw blurRad=50800 dist=38100 dir=18900000 algn=bl 40000",
        "outerShdw blurRad=50800 dist=38100 dir=16200000 40000",
        "outerShdw blurRad=50800 dist=38100 dir=13500000 algn=br 40000",
        "innerShdw blurRad=63500 dist=50800 dir=13500000 50000",
        "innerShdw blurRad=63500 dist=50800 dir=16200000 50000",
        "innerShdw blurRad=63500 dist=50800 dir=18900000 50000",
        "innerShdw blurRad=63500 dist=50800 dir=10800000 50000",
        "innerShdw blurRad=114300 100000",
        "innerShdw blurRad=63500 dist=50800 50000",
        "innerShdw blurRad=63500 dist=50800 dir=8100000 50000",
        "innerShdw blurRad=63500 dist=50800 dir=5400000 50000",
        "innerShdw blurRad=63500 dist=50800 dir=2700000 50000",
        "outerShdw blurRad=76200 dir=13500000 sy=23000 kx=1200000 algn=br 20000",
        "outerShdw blurRad=76200 dir=18900000 sy=23000 kx=-1200000 algn=bl 20000",
        "outerShdw blurRad=152400 dist=317500 dir=5400000 sx=90000 sy=-19000 15000",
        "outerShdw blurRad=76200 dist=12700 dir=8100000 sy=-23000 kx=800400 algn=br 20000",
        "outerShdw blurRad=76200 dist=12700 dir=2700000 sy=-23000 kx=-800400 algn=bl 20000",
    ];

    /// <summary>The reflections that have numbers (MsoReflectionType), from 1 on: how much is seen at the beginning and at the end, how far it goes, how far off it is.</summary>
    static readonly (int Start, int End, int Size, int Distance)[] Reflections = [(52000, 300, 35000, 0), (50000, 300, 55000, 0), (50000, 300, 90000, 0), (50000, 300, 38500, 50800), (50000, 300, 55500, 50800), (50000, 300, 90000, 50800), (50000, 275, 40000, 101600), (50000, 300, 55500, 101600), (50000, 295, 92000, 101600)],
        // Those of letters are others under the same numbers (measured of PowerPoint).
        LetterReflections = [(55000, 300, 45500, 0), (60000, 900, 58000, 0), (55000, 50, 85000, 0), (50000, 300, 50000, 29997), (60000, 900, 60000, 29997), (55000, 50, 85000, 29997), (50000, 300, 50000, 60007), (60000, 900, 60000, 60007), (55000, 50, 85000, 60007)];

    /// <summary>The widths of the soft edges that have numbers (MsoSoftEdgeType), from 1 on, in points.</summary>
    static readonly double[] SoftEdges = [1, 2.5, 5, 10, 25, 50];

    static readonly string[] ShadowNames = ["outerShdw", "innerShdw", "prstShdw"];

    public FormatPlace Place => place;

    /// <summary>The effects that are seen: those said, or those of the style.</summary>
    XElement? Seen => place.Properties?.Element(A + "effectLst") ?? place.StyledEffects;

    /// <summary>The effects Excel keeps while they are not seen.</summary>
    XElement? Kept => Dml.Extension(place.Properties, HiddenEffects)?.Element(A + "effectLst");

    static XElement? Shadow(XElement? list) => list?.Elements().FirstOrDefault(e => ShadowNames.Contains(e.Name.LocalName));

    /// <summary>The shadow, seen or kept; null for none.</summary>
    XElement? Shade => Shadow(Seen) ?? Shadow(Kept);

    /// <summary>Changes the list of effects; what the style gives is written out first.</summary>
    void Alter(Action<XElement> change) => place.Change(() =>
    {
        var properties = place.Made;
        var list = properties.Element(A + "effectLst") ?? Dml.Put(properties, place.StyledEffects is { } styled ? new XElement(styled) : new XElement(A + "effectLst"), place.Order);
        change(list);
        if (!list.HasElements && place.StyledEffects == null && Kept == null)
            list.Remove();
    });

    /// <summary>The list of effects kept while they are not seen, with the one that says none beside it.</summary>
    XElement Hidden()
    {
        if (Kept is { } kept)
            return kept;
        var properties = place.Made;
        if (properties.Element(A + "effectLst") == null)
            Dml.Put(properties, new XElement(A + "effectLst"), place.Order);
        var list = new XElement(A + "effectLst");
        Dml.Extend(properties, HiddenEffects, new XElement(Dml.A14 + "hiddenEffects", new XAttribute(XNamespace.Xmlns + "a14", Dml.A14.NamespaceName), list), place.Order);
        return Kept!;
    }

    // ---- Shadow

    /// <summary>What a shadow is that is said nothing of: a little to the right and below.</summary>
    static XElement UsualShadow() => new(A + "outerShdw", new XAttribute("blurRad", "63500"), new XAttribute("dist", "37357"), new XAttribute("dir", "2700000"), new XAttribute("rotWithShape", "0"),
        new XElement(A + "scrgbClr", new XAttribute("r", "0"), new XAttribute("g", "0"), new XAttribute("b", "0")));

    static readonly XElement NoShadow = UsualShadow();

    public bool HasShadow
    {
        get => Shadow(Seen) != null;
        set
        {
            if (value == HasShadow)
                return;
            place.Change(() =>
            {
                if (value)
                {
                    var shadow = Shadow(Kept) is { } kept ? new XElement(kept) : UsualShadow();
                    Shadow(Kept)?.Remove();
                    if (Kept is { HasElements: false })
                        Dml.Extend(place.Made, HiddenEffects, null, place.Order);
                    PutShadow(Dml.Child(place.Made, "effectLst", place.Order), shadow);
                }
                else
                {
                    var shadow = new XElement(Shadow(Seen)!);
                    var list = place.Made.Element(A + "effectLst") ?? Dml.Put(place.Made, new XElement(place.StyledEffects!), place.Order);
                    Shadow(list)?.Remove();
                    if (!place.IsText)
                        PutShadow(Hidden(), shadow);
                }
            });
        }
    }

    /// <summary>Puts a shadow into the properties of a shape: in its place, or where Excel keeps one that is not seen.</summary>
    /// <param name="obscured">Whether it is seen only outside of the shape.</param>
    internal static void Lay(XElement properties, XElement shadow, bool seen, bool obscured)
    {
        if (obscured)
            Dml.Extend(properties, Obscured, ObscuredMark(), Dml.ShapeOrder);
        if (seen)
            PutShadow(Dml.Child(properties, "effectLst", Dml.ShapeOrder), shadow);
        else
            Dml.Extend(properties, HiddenEffects, new XElement(Dml.A14 + "hiddenEffects", new XAttribute(XNamespace.Xmlns + "a14", Dml.A14.NamespaceName), new XElement(A + "effectLst", shadow)), Dml.ShapeOrder);
    }

    /// <summary>The shadow in the properties of a shape, seen or not.</summary>
    internal static (XElement? Shadow, bool IsSeen) Laid(XElement properties) =>
        Shadow(properties.Element(A + "effectLst")) is { } seen ? (seen, true) : (Shadow(Dml.Extension(properties, HiddenEffects)?.Element(A + "effectLst")), false);

    static void PutShadow(XElement list, XElement shadow)
    {
        Shadow(list)?.Remove();
        Dml.Put(list, shadow, Dml.EffectOrder);
    }

    /// <summary>Changes the shadow; of what has none one is made that is not seen, as Excel does.</summary>
    void AlterShadow(Action<XElement> change)
    {
        if (HasShadow)
        {
            Alter(list => change(Shadow(list)!));
            return;
        }
        place.Change(() =>
        {
            var list = Hidden();
            if (Shadow(list) == null)
                PutShadow(list, UsualShadow());
            change(Shadow(list)!);
        });
    }

    static XElement Made(string text)
    {
        var parts = text.Split(' ');
        var made = new XElement(A + parts[0], parts[1..^1].Select(p => p.Split('=')).Select(p => new XAttribute(p[0], p[1])));
        var old = parts[0] == "prstShdw";
        var color = old ? new XElement(A + "scrgbClr", new XAttribute("r", "0"), new XAttribute("g", "0"), new XAttribute("b", "0")) : new XElement(A + "prstClr", new XAttribute("val", "black"));
        if (parts[^1] != "100000")
            color.Add(new XElement(A + "alpha", new XAttribute("val", parts[^1])));
        made.Add(color);
        return made;
    }

    public static int ShadowCount => Shadows.Length;

    /// <summary>The number of the shadow (MsoShadowType); 0 for one that has none.</summary>
    public int ShadowNumber
    {
        get
        {
            if (Shade is not { } shadow)
                return 0;
            if (shadow.Name.LocalName == "prstShdw")
                return int.TryParse(((string?)shadow.Attribute("prst"))?[4..], NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : 0;
            for (var i = 20; i < Shadows.Length; i++)
            {
                if (Same(Made(Shadows[i]), shadow))
                    return i + 1;
            }
            return 0;
        }
        set => place.Change(() =>
        {
            var made = Made(Shadows[value - 1]);
            if (Kept is { } kept)
            {
                Shadow(kept)?.Remove();
                if (!kept.HasElements)
                    Dml.Extend(place.Made, HiddenEffects, null, place.Order);
            }
            var list = place.Made.Element(A + "effectLst") ?? Dml.Put(place.Made, place.StyledEffects is { } styled ? new XElement(styled) : new XElement(A + "effectLst"), place.Order);
            PutShadow(list, made);
            // The two shadows that look like an edge have no line beside them (measured).
            if (value is 17 or 18)
            {
                var line = Dml.Child(place.Made, "ln", place.Order);
                line.Elements().Where(Dml.IsFill).Remove();
                line.AddFirst(new XElement(A + "noFill"));
            }
        });
    }

    static bool Same(XElement a, XElement b) => a.Name == b.Name && a.Attributes().Count() == b.Attributes().Count(t => !t.IsNamespaceDeclaration) && a.Attributes().All(t => (string?)b.Attribute(t.Name) == t.Value)
        && Dml.Color(a) is { } x && Dml.Color(b) is { } y && x.Name == y.Name && (string?)x.Attribute("val") == (string?)y.Attribute("val") && DrawingColors.Alpha(x) == DrawingColors.Alpha(y);

    /// <summary>Whether the shadow falls inside the shape; null for one of the old ones, and where there is none.</summary>
    public bool? InnerShadow
    {
        get => Shade?.Name.LocalName switch { "innerShdw" => true, "outerShdw" => false, _ => null };
        set
        {
            if (value is not { } inner || InnerShadow == inner)
                return;
            place.Change(() =>
            {
                var made = inner ? new XElement(A + "innerShdw", Dml.Color(UsualShadow())) : UsualShadow();
                if (HasShadow)
                {
                    var list = Dml.Child(place.Made, "effectLst", place.Order);
                    PutShadow(list, made);
                }
                else
                    PutShadow(Hidden(), made);
            });
        }
    }

    public bool IsOldShadow => Shade?.Name.LocalName == "prstShdw";

    public bool KnowsShadow => Shade != null;

    const string Obscured = "{53640926-AAD7-44D8-BBD7-CCE9431645EC}";

    /// <summary>Whether the shadow is as if the shape were filled, though it is not: said in an extension beside the effects.</summary>
    public bool ShadowObscured
    {
        get => IsObscured(place.Properties);
        set => place.Change(() => Dml.Extend(place.Made, Obscured, value ? ObscuredMark() : null, place.Order));
    }

    internal static bool IsObscured(XElement? properties) => (string?)Dml.Extension(properties, Obscured)?.Attribute("val") is "1" or "true";

    static XElement ObscuredMark() => new(Dml.A14 + "shadowObscured", new XAttribute(XNamespace.Xmlns + "a14", Dml.A14.NamespaceName), new XAttribute("val", "1"));

    public ColorSlot ShadowColor => new(place, () => Dml.Color(Shade), color => AlterColor(color), null);

    void AlterColor(XElement color)
    {
        var shadow = Shadow(place.Properties?.Element(A + "effectLst")) ?? Shadow(Kept);
        if (shadow == null)
        {
            if (place.StyledEffects is { } styled && Shadow(styled) != null)
                shadow = Shadow(Dml.Put(place.Made, new XElement(styled), place.Order));
            else
            {
                PutShadow(Hidden(), UsualShadow());
                shadow = Shadow(Kept);
            }
        }
        shadow!.Elements().Where(Dml.IsColor).Remove();
        shadow.AddFirst(color);
    }

    public double Blur
    {
        get => Shade is { Name.LocalName: not "prstShdw" } shadow ? Dml.Number(shadow, "blurRad", 0) / 12700 : 5;
        set => AlterShadow(shadow =>
        {
            if (shadow.Name.LocalName != "prstShdw")
                shadow.SetAttributeValue("blurRad", Dml.Text(value * 12700));
        });
    }

    /// <summary>How far the shadow lies to the right of what throws it and below it, in points.</summary>
    public (double X, double Y) Offset
    {
        get
        {
            var shadow = Shade ?? NoShadow;
            var (distance, direction) = (Dml.Number(shadow, "dist", 0) / 12700, Dml.Number(shadow, "dir", 0) / 60000 * Math.PI / 180);
            return (distance * Math.Cos(direction), distance * Math.Sin(direction));
        }
        set => AlterShadow(shadow =>
        {
            var direction = Math.Atan2(value.Y, value.X) * 180 / Math.PI;
            shadow.SetAttributeValue("dist", Dml.Text(Math.Sqrt(value.X * value.X + value.Y * value.Y) * 12700));
            shadow.SetAttributeValue("dir", Dml.Text((direction < 0 ? direction + 360 : direction) * 60000));
        });
    }

    /// <summary>How large the shadow is, in percent of what throws it.</summary>
    public double ShadowSize
    {
        get => Shade is { Name.LocalName: "outerShdw" } shadow ? Dml.Number(shadow, "sx", 100000) / 1000 : 100;
        set => AlterShadow(shadow =>
        {
            if (shadow.Name.LocalName != "outerShdw")
                return;
            var size = value == 100 ? null : Dml.Text(value * 1000);
            shadow.SetAttributeValue("sx", size);
            shadow.SetAttributeValue("sy", size);
        });
    }

    public double ShadowTransparency
    {
        get => 1 - DrawingColors.Alpha(Dml.Color(Shade));
        set => AlterShadow(shadow =>
        {
            if (Dml.Color(shadow) is { } color)
                DrawingColors.SetAlpha(color, 1 - value);
        });
    }

    /// <summary>Whether the shadow turns with what throws it; null for one of which that cannot be said.</summary>
    public bool? ShadowTurns
    {
        get => Shade is not { } shadow ? false : shadow.Name.LocalName == "outerShdw" ? (string?)shadow.Attribute("rotWithShape") is not ("0" or "false") : null;
        set => AlterShadow(shadow =>
        {
            if (shadow.Name.LocalName == "outerShdw")
                shadow.SetAttributeValue("rotWithShape", value == true ? null : "0");
        });
    }

    // ---- Glow

    XElement? Shine => Seen?.Element(A + "glow");

    public double Glow
    {
        get => Dml.Number(Shine, "rad", 0) / 12700;
        set
        {
            if (value == 0 && Shine == null)
                return;
            Alter(list =>
            {
                if (value == 0)
                    list.Elements(A + "glow").Remove();
                else
                    MadeGlow(list).SetAttributeValue("rad", Dml.Text(value * 12700));
            });
        }
    }

    public bool HasGlow => Shine != null;

    static XElement MadeGlow(XElement list) => list.Element(A + "glow") ?? Dml.Put(list, new XElement(A + "glow", new XAttribute("rad", "0"),
        new XElement(A + "scrgbClr", new XAttribute("r", "0"), new XAttribute("g", "0"), new XAttribute("b", "0"))), Dml.EffectOrder);

    public ColorSlot GlowColor => new(place, () => Dml.Color(Shine), color =>
    {
        var properties = place.Made;
        var list = properties.Element(A + "effectLst") ?? Dml.Put(properties, place.StyledEffects is { } styled ? new XElement(styled) : new XElement(A + "effectLst"), place.Order);
        MadeGlow(list).ReplaceNodes(color);
    }, null);

    public double GlowTransparency
    {
        get => 1 - DrawingColors.Alpha(Dml.Color(Shine));
        set => Alter(list => DrawingColors.SetAlpha(Dml.Color(MadeGlow(list))!, 1 - value));
    }

    // ---- Soft edge

    public double SoftEdge
    {
        get => Dml.Number(Seen?.Element(A + "softEdge"), "rad", 0) / 12700;
        set
        {
            if (value == 0 && Seen?.Element(A + "softEdge") == null)
                return;
            Alter(list =>
            {
                list.Elements(A + "softEdge").Remove();
                if (value > 0)
                    Dml.Put(list, new XElement(A + "softEdge", new XAttribute("rad", Dml.Text(value * 12700))), Dml.EffectOrder);
            });
        }
    }

    /// <summary>The number of the soft edge (MsoSoftEdgeType), 0 for none and for a width that has no number.</summary>
    public int SoftEdgeNumber
    {
        get => Array.IndexOf(SoftEdges, SoftEdge) + 1;
        set => SoftEdge = value == 0 ? 0 : SoftEdges[value - 1];
    }

    public static int SoftEdgeCount => SoftEdges.Length;

    // ---- Reflection

    XElement? Mirror => Seen?.Element(A + "reflection");

    public bool HasReflection => Mirror != null;

    /// <summary>The number of the reflection (MsoReflectionType): 0 for none, -2 for one that has no number.</summary>
    public int ReflectionNumber
    {
        get
        {
            if (Mirror is not { } mirror)
                return 0;
            var said = ((int)Dml.Number(mirror, "stA", 100000), (int)Dml.Number(mirror, "endA", 0), (int)Dml.Number(mirror, "endPos", 100000), (int)Dml.Number(mirror, "dist", 0));
            return Dml.Number(mirror, "blurRad", 0) == 6350 && Array.IndexOf(place.IsText ? LetterReflections : Reflections, said) is >= 0 and var at ? at + 1 : -2;
        }
        set => Alter(list =>
        {
            list.Elements(A + "reflection").Remove();
            if (value == 0)
                return;
            var (start, end, size, distance) = (place.IsText ? LetterReflections : Reflections)[value - 1];
            Dml.Put(list, new XElement(A + "reflection", new XAttribute("blurRad", "6350"), new XAttribute("stA", start), new XAttribute("endA", end), new XAttribute("endPos", size), distance > 0 ? new XAttribute("dist", distance) : null,
                new XAttribute("dir", "5400000"), new XAttribute("sy", "-100000"), new XAttribute("algn", "bl"), new XAttribute("rotWithShape", "0")), Dml.EffectOrder);
        });
    }

    public static int ReflectionCount => Reflections.Length;

    /// <summary>A number of the reflection by its attribute, null where there is none.</summary>
    public double? ReflectionPart(string name, double usual) => Mirror is { } mirror ? Dml.Number(mirror, name, usual) : null;

    public void SetReflectionPart(string name, double value) => Alter(list =>
        (list.Element(A + "reflection") ?? Dml.Put(list, new XElement(A + "reflection", new XAttribute("dir", "5400000"), new XAttribute("sy", "-100000"), new XAttribute("algn", "bl"), new XAttribute("rotWithShape", "0")), Dml.EffectOrder))
        .SetAttributeValue(name, Dml.Text(value)));
}
