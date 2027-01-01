using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Pptx;

/// <summary>
/// The effects of PowerPoint's gallery: their numbers in the file, their lengths and directions, and the time nodes that make them. Measured: each effect added by PowerPoint 365's object model with each
/// direction it takes, and the nodes it saved. What a program draws is in the nodes; the numbers only name the effect to PowerPoint's animation pane.
/// </summary>
sealed partial class SlideTiming
{
    /// <param name="Moves">The number of an effect that has something come or go; 0 for none.</param>
    /// <param name="Stresses">The number of an effect that changes what is there; 0 for none.</param>
    /// <param name="Length">In thousandths of a second; less than 0 for as long as the slide shows.</param>
    /// <param name="Ways">Its directions, the usual one first.</param>
    sealed record Preset(SlideEffectKind Kind, int Moves, int Stresses, long Length, params EffectDirection[] Ways);

    static readonly EffectDirection[] Sides = [EffectDirection.Bottom, EffectDirection.Left, EffectDirection.Right, EffectDirection.Top];
    static readonly EffectDirection[] Corners = [EffectDirection.BottomLeft, EffectDirection.TopLeft, EffectDirection.TopRight, EffectDirection.BottomRight];
    static readonly EffectDirection[] Lines = [EffectDirection.Horizontal, EffectDirection.Vertical];

    static Preset[]? presets;

    static Preset[] Presets => presets ??=
    [
        new(SlideEffectKind.Appear, 1, 0, 1),
        new(SlideEffectKind.FlyIn, 2, 0, 500, [.. Sides, .. Corners]),
        new(SlideEffectKind.Blinds, 3, 0, 500, Lines),
        new(SlideEffectKind.Box, 4, 0, 2000, EffectDirection.In, EffectDirection.Out),
        new(SlideEffectKind.Checkerboard, 5, 0, 500, Lines),
        new(SlideEffectKind.Circle, 6, 0, 2000, EffectDirection.In, EffectDirection.Out),
        new(SlideEffectKind.Diamond, 8, 0, 2000, EffectDirection.In, EffectDirection.Out),
        new(SlideEffectKind.Dissolve, 9, 0, 500),
        new(SlideEffectKind.Fade, 10, 0, 500),
        new(SlideEffectKind.PeekIn, 12, 0, 500, Sides),
        new(SlideEffectKind.Plus, 13, 0, 2000, EffectDirection.In, EffectDirection.Out),
        new(SlideEffectKind.RandomBars, 14, 0, 500, Lines),
        new(SlideEffectKind.Split, 16, 0, 500, EffectDirection.VerticalIn, EffectDirection.VerticalOut, EffectDirection.HorizontalIn, EffectDirection.HorizontalOut),
        new(SlideEffectKind.Stretch, 17, 0, 500, [EffectDirection.Horizontal, .. Sides]),
        new(SlideEffectKind.Strips, 18, 0, 500, Corners),
        new(SlideEffectKind.BasicSwivel, 19, 0, 5000, Lines),
        new(SlideEffectKind.Wedge, 20, 0, 2000),
        new(SlideEffectKind.Wheel, 21, 0, 2000),
        new(SlideEffectKind.Wipe, 22, 0, 500, Sides),
        new(SlideEffectKind.BasicZoom, 23, 0, 500, EffectDirection.In, EffectDirection.Out, EffectDirection.InSlightly, EffectDirection.OutSlightly, EffectDirection.Center),
        new(SlideEffectKind.Bounce, 26, 0, 2000),
        new(SlideEffectKind.GrowAndTurn, 31, 0, 1000),
        new(SlideEffectKind.FloatUp, 42, 0, 1000),
        new(SlideEffectKind.Swivel, 45, 0, 2000),
        new(SlideEffectKind.FloatDown, 47, 0, 1000),
        new(SlideEffectKind.Zoom, 53, 0, 500, EffectDirection.In, EffectDirection.Center),
        new(SlideEffectKind.Expand, 55, 0, 1000),
        new(SlideEffectKind.FillColor, 0, 1, 2000),
        new(SlideEffectKind.FontColor, 0, 3, 2000),
        new(SlideEffectKind.FontSize, 0, 4, 2000),
        new(SlideEffectKind.GrowShrink, 0, 6, 2000),
        new(SlideEffectKind.LineColor, 0, 7, 2000),
        new(SlideEffectKind.Spin, 0, 8, 2000),
        new(SlideEffectKind.Transparency, 0, 9, -1),
        new(SlideEffectKind.BoldFlash, 0, 10, 2000),
        new(SlideEffectKind.BoldReveal, 0, 15, -1),
        new(SlideEffectKind.BrushColor, 0, 16, 500),
        new(SlideEffectKind.Underline, 0, 18, 500),
        new(SlideEffectKind.ObjectColor, 0, 19, 500),
        new(SlideEffectKind.ColorWave, 0, 20, 1000),
        new(SlideEffectKind.ComplementaryColor, 0, 21, 500),
        new(SlideEffectKind.ComplementaryColor2, 0, 22, 500),
        new(SlideEffectKind.ContrastingColor, 0, 23, 500),
        new(SlideEffectKind.Darken, 0, 24, 500),
        new(SlideEffectKind.Desaturate, 0, 25, 500),
        new(SlideEffectKind.Pulse, 0, 26, 500),
        new(SlideEffectKind.ColorPulse, 0, 27, 500),
        new(SlideEffectKind.GrowWithColor, 0, 28, 500),
        new(SlideEffectKind.Lighten, 0, 30, 500),
        new(SlideEffectKind.Teeter, 0, 32, 1000),
        new(SlideEffectKind.Wave, 0, 34, 500),
    ];

    static Preset? Of(SlideEffectKind kind, SlideEffectClass @class) => Presets.FirstOrDefault(p => p.Kind == kind && (@class == SlideEffectClass.Emphasis ? p.Stresses : @class is SlideEffectClass.Entrance or SlideEffectClass.Exit ? p.Moves : 0) != 0);

    /// <summary>Whether an effect has something come or go; else it changes what is there. Null for one of neither kind.</summary>
    public static bool? Comes(SlideEffectKind kind) => Presets.FirstOrDefault(p => p.Kind == kind) is { } preset ? preset.Moves != 0 : null;

    public static SlideEffectClass ClassOf(XElement time) => (string?)time.Attribute("presetClass") switch
    {
        "entr" => SlideEffectClass.Entrance,
        "exit" => SlideEffectClass.Exit,
        "emph" => SlideEffectClass.Emphasis,
        "path" => SlideEffectClass.Path,
        "mediacall" => SlideEffectClass.Media,
        _ => SlideEffectClass.Other,
    };

    public static SlideEffectKind KindOf(XElement time)
    {
        var number = time.Long("presetID") ?? 0;
        return ClassOf(time) switch
        {
            SlideEffectClass.Entrance or SlideEffectClass.Exit => Presets.FirstOrDefault(p => p.Moves != 0 && p.Moves == number)?.Kind ?? SlideEffectKind.Other,
            SlideEffectClass.Emphasis => Presets.FirstOrDefault(p => p.Stresses != 0 && p.Stresses == number)?.Kind ?? SlideEffectKind.Other,
            SlideEffectClass.Path => SlideEffectKind.Path,
            SlideEffectClass.Media => number switch { 1 => SlideEffectKind.Play, 2 => SlideEffectKind.Pause, 3 => SlideEffectKind.Stop, _ => SlideEffectKind.Other },
            _ => SlideEffectKind.Other,
        };
    }

    /// <summary>The directions an effect has, the usual one first.</summary>
    public static IReadOnlyList<EffectDirection> Ways(SlideEffectKind kind, SlideEffectClass @class)
    {
        var ways = Of(kind, @class)?.Ways ?? [];
        // What leaves shrinks as a rule, where what comes grows.
        return @class == SlideEffectClass.Exit && kind is SlideEffectKind.BasicZoom or SlideEffectKind.Zoom && @class == SlideEffectClass.Exit ? [EffectDirection.Out, .. ways.Where(w => w != EffectDirection.Out && (kind == SlideEffectKind.BasicZoom || w != EffectDirection.In))] : ways;
    }

    /// <summary>The number by which the file names a direction (presetSubtype).</summary>
    static int Number(EffectDirection way, bool leaves) => way switch
    {
        EffectDirection.Top => 1,
        EffectDirection.Right => 2,
        EffectDirection.TopRight => 3,
        EffectDirection.Bottom => 4,
        EffectDirection.Vertical => 5,
        EffectDirection.BottomRight => 6,
        EffectDirection.Left => 8,
        EffectDirection.TopLeft => 9,
        EffectDirection.Horizontal => 10,
        EffectDirection.BottomLeft => 12,
        EffectDirection.In => 16,
        EffectDirection.VerticalIn => 21,
        EffectDirection.HorizontalIn => 26,
        EffectDirection.Out => 32,
        EffectDirection.VerticalOut => 37,
        EffectDirection.HorizontalOut => 42,
        EffectDirection.InSlightly => 272,
        EffectDirection.OutSlightly => 288,
        _ => leaves ? 544 : 528,
    };

    public static EffectDirection? WayOf(XElement time)
    {
        var (kind, @class) = (KindOf(time), ClassOf(time));
        foreach (var way in Ways(kind, @class))
        {
            if (Number(way, @class == SlideEffectClass.Exit) == time.Long("presetSubtype"))
                return way;
        }
        return null;
    }

    /// <summary>Whether an effect has a color of its own; which one it has where none is said.</summary>
    public static StyleColor? UsualColor(SlideEffectKind kind) => kind switch
    {
        SlideEffectKind.FillColor or SlideEffectKind.LineColor or SlideEffectKind.FontColor or SlideEffectKind.BrushColor or SlideEffectKind.ObjectColor or SlideEffectKind.ColorWave or SlideEffectKind.GrowWithColor => StyleColor.FromTheme(5),
        SlideEffectKind.ColorPulse => StyleColor.FromTheme(0),
        _ => null,
    };

    /// <summary>How much an effect does where nothing is said: degrees of a turn, a part of the size, how transparent, how many spokes.</summary>
    public static double? UsualAmount(SlideEffectKind kind) => kind switch
    {
        SlideEffectKind.Spin => 360,
        SlideEffectKind.GrowShrink or SlideEffectKind.FontSize => 1.5,
        SlideEffectKind.Transparency => 0.5,
        SlideEffectKind.Wheel => 1,
        _ => null,
    };

    // ---- The nodes

    /// <summary>What makes the nodes of one effect: what it moves and how long it takes.</summary>
    sealed class Maker(SlideTiming timing, Func<XElement> target, long length)
    {
        static XAttribute? Said(string name, object? value) => value == null ? null : new XAttribute(name, value);

        public long Part(double share) => Math.Max(1, (long)Math.Round(length * share));

        object Long(long time) => length < 0 ? "indefinite" : time;

        /// <summary>The time a movement takes: all the effect's if nothing is said.</summary>
        public XElement Time(string? fill = "hold", long? lasts = null, long? begins = null, bool back = false, params XAttribute?[] more) => new(P + "cTn", timing.Id(), new XAttribute("dur", Long(lasts ?? length)), more, back ? new XAttribute("autoRev", 1) : null, Said("fill", fill),
            begins is { } at ? Begins(After(at.ToString(CultureInfo.InvariantCulture))) : null);

        public XElement Behavior(XElement time, string? attribute, params XAttribute[] more) => new(P + "cBhvr", more, time, target(), attribute == null ? null : new XElement(P + "attrNameLst", attribute.Split(' ').Select(a => new XElement(P + "attrName", a))));

        static XElement Value(string text) => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out _) ? new XElement(P + "fltVal", new XAttribute("val", text)) : new XElement(P + "strVal", new XAttribute("val", text));

        /// <summary>A number of the object that goes from one value to another, or through several.</summary>
        public XElement Moves(string attribute, string? fill, bool added, params (int At, string Value, string? Formula)[] steps) => new(P + "anim", new XAttribute("calcmode", "lin"), new XAttribute("valueType", "num"),
            Behavior(Time(fill), attribute, added ? [new XAttribute("additive", "base")] : []),
            new XElement(P + "tavLst", steps.Select(s => new XElement(P + "tav", new XAttribute("tm", s.At), Said("fmla", s.Formula), new XElement(P + "val", Value(s.Value))))));

        public XElement Filter(string filter, bool leaves, XElement? time = null) => new(P + "animEffect", new XAttribute("transition", leaves ? "out" : "in"), new XAttribute("filter", filter), Behavior(time ?? Time(null), null));

        /// <summary>Has the object seen, or no longer.</summary>
        public XElement Seen(bool seen, long at) => new(P + "set", new XElement(P + "cBhvr", new XElement(P + "cTn", timing.Id(), new XAttribute("dur", 1), new XAttribute("fill", "hold"), Begins(After(at.ToString(CultureInfo.InvariantCulture)))), target(),
            new XElement(P + "attrNameLst", new XElement(P + "attrName", "style.visibility"))), new XElement(P + "to", new XElement(P + "strVal", new XAttribute("val", seen ? "visible" : "hidden"))));

        static XAttribute[] Texts(string attribute) => attribute.StartsWith("style.", StringComparison.Ordinal) && attribute != "style.opacity" ? [new XAttribute("override", "childStyle")] : [];

        public XElement Set(string attribute, object value, XElement time) => new(P + "set", Behavior(time, attribute, Texts(attribute)), new XElement(P + "to", value is string text ? new XElement(P + "strVal", new XAttribute("val", text)) : value));

        /// <summary>A color that goes over to another, or is shifted in hue, saturation and luminance.</summary>
        public XElement Colors(string attribute, XElement time, XElement? to, (long Hue, long Saturation, long Luminance) by = default) => new(P + "animClr", new XAttribute("clrSpc", to == null ? "hsl" : "rgb"), new XAttribute("dir", "cw"), Behavior(time, attribute, Texts(attribute)),
            to != null ? new XElement(P + "to", to) : new XElement(P + "by", new XElement(P + "hsl", new XAttribute("h", by.Hue), new XAttribute("s", by.Saturation), new XAttribute("l", by.Luminance))));

        public XElement Turns(double degrees, XElement time) => new(P + "animRot", new XAttribute("by", (long)Math.Round(degrees * 60000)), Behavior(time, "r"));

        public XElement Scales(double part, XElement time) => new(P + "animScale", Behavior(time, null), new XElement(P + "by", new XAttribute("x", (long)Math.Round(part * 100000)), new XAttribute("y", (long)Math.Round(part * 100000))));

        public XElement Goes(string path, XElement time) => new(P + "animMotion", new XAttribute("origin", "layout"), new XAttribute("path", path), new XAttribute("pathEditMode", "relative"), new XAttribute("ptsTypes", ""), Behavior(time, "ppt_x ppt_y"));
    }

    /// <summary>The part of an effect that moves numbers of the object: from where each comes, or where it goes; "#" before them is where the object stands.</summary>
    static (string Attribute, string Away)[] Moved(SlideEffectKind kind, EffectDirection way, bool leaves)
    {
        static (string, string)[] Sized(string part, bool middle = false) => [("ppt_w", part == "0" ? part : part + "*#ppt_w"), ("ppt_h", part == "0" ? part : part + "*#ppt_h"), .. middle ? [("ppt_x", "0.5"), ("ppt_y", "0.5")] : Array.Empty<(string, string)>()];
        switch (kind)
        {
            case SlideEffectKind.FlyIn:
                return
                [
                    ("ppt_x", way is EffectDirection.Left or EffectDirection.TopLeft or EffectDirection.BottomLeft ? "0-#ppt_w/2" : way is EffectDirection.Right or EffectDirection.TopRight or EffectDirection.BottomRight ? "1+#ppt_w/2" : "#ppt_x"),
                    ("ppt_y", way is EffectDirection.Top or EffectDirection.TopLeft or EffectDirection.TopRight ? "0-#ppt_h/2" : way is EffectDirection.Bottom or EffectDirection.BottomLeft or EffectDirection.BottomRight ? "1+#ppt_h/2" : "#ppt_y"),
                ];
            case SlideEffectKind.PeekIn:
                return way switch
                {
                    EffectDirection.Top => [("ppt_y", "#ppt_y-#ppt_h*1.125000")],
                    EffectDirection.Left => [("ppt_x", "#ppt_x-#ppt_w*1.125000")],
                    EffectDirection.Right => [("ppt_x", "#ppt_x+#ppt_w*1.125000")],
                    _ => [("ppt_y", "#ppt_y+#ppt_h*1.125000")],
                };
            case SlideEffectKind.Stretch:
                return way switch
                {
                    EffectDirection.Top => [("ppt_x", "#ppt_x"), ("ppt_y", "#ppt_y-#ppt_h/2"), ("ppt_w", "#ppt_w"), ("ppt_h", "0")],
                    EffectDirection.Bottom => [("ppt_x", "#ppt_x"), ("ppt_y", "#ppt_y+#ppt_h/2"), ("ppt_w", "#ppt_w"), ("ppt_h", "0")],
                    EffectDirection.Left => [("ppt_x", "#ppt_x-#ppt_w/2"), ("ppt_y", "#ppt_y"), ("ppt_w", "0"), ("ppt_h", "#ppt_h")],
                    EffectDirection.Right => [("ppt_x", "#ppt_x+#ppt_w/2"), ("ppt_y", "#ppt_y"), ("ppt_w", "0"), ("ppt_h", "#ppt_h")],
                    _ => [("ppt_w", "0"), ("ppt_h", "#ppt_h")],
                };
            case SlideEffectKind.BasicZoom:
                return way switch
                {
                    EffectDirection.Center => Sized("0", true),
                    EffectDirection.In => Sized(leaves ? "4" : "0"),
                    EffectDirection.Out => Sized(leaves ? "0" : "4"),
                    EffectDirection.InSlightly => Sized(leaves ? "4/3" : "2/3"),
                    _ => Sized(leaves ? "2/3" : "4/3"),
                };
            case SlideEffectKind.Zoom:
                return Sized("0", way == EffectDirection.Center);
            case SlideEffectKind.GrowAndTurn:
                return [("ppt_w", "0"), ("ppt_h", "0"), ("style.rotation", "90")];
            case SlideEffectKind.FloatUp or SlideEffectKind.FloatDown:
                return [("ppt_x", "#ppt_x"), ("ppt_y", kind == SlideEffectKind.FloatUp ? "#ppt_y+.1" : "#ppt_y-.1")];
            case SlideEffectKind.Expand:
                return [("ppt_w", "#ppt_w*0.70"), ("ppt_h", "#ppt_h")];
            default:
                return [];
        }
    }

    /// <summary>The filter through which an object comes or goes; null for none.</summary>
    static string? Through(SlideEffectKind kind, EffectDirection way, bool leaves, double amount) => kind switch
    {
        SlideEffectKind.Blinds => way == EffectDirection.Vertical ? "blinds(vertical)" : "blinds(horizontal)",
        SlideEffectKind.RandomBars => way == EffectDirection.Vertical ? "randombar(vertical)" : "randombar(horizontal)",
        SlideEffectKind.Checkerboard => way == EffectDirection.Vertical ? "checkerboard(down)" : "checkerboard(across)",
        SlideEffectKind.Box => way == EffectDirection.Out ? "box(out)" : "box(in)",
        SlideEffectKind.Circle => way == EffectDirection.Out ? "circle(out)" : "circle(in)",
        SlideEffectKind.Diamond => way == EffectDirection.Out ? "diamond(out)" : "diamond(in)",
        SlideEffectKind.Plus => way == EffectDirection.Out ? "plus(out)" : "plus(in)",
        SlideEffectKind.Dissolve => "dissolve",
        SlideEffectKind.Wedge => "wedge",
        SlideEffectKind.Wheel => $"wheel({((int)amount).ToString(CultureInfo.InvariantCulture)})",
        SlideEffectKind.Split => way switch { EffectDirection.HorizontalIn => "barn(inHorizontal)", EffectDirection.HorizontalOut => "barn(outHorizontal)", EffectDirection.VerticalOut => "barn(outVertical)", _ => "barn(inVertical)" },
        SlideEffectKind.Strips => way switch { EffectDirection.TopLeft => "strips(upLeft)", EffectDirection.TopRight => "strips(upRight)", EffectDirection.BottomRight => "strips(downRight)", _ => "strips(downLeft)" },
        SlideEffectKind.Wipe => way switch { EffectDirection.Top => "wipe(up)", EffectDirection.Left => "wipe(left)", EffectDirection.Right => "wipe(right)", _ => "wipe(down)" },
        // What peeks in is uncovered from the side it comes from, so the filter runs the other way than the object.
        SlideEffectKind.PeekIn => way switch
        {
            EffectDirection.Top => leaves ? "wipe(up)" : "wipe(down)",
            EffectDirection.Left => leaves ? "wipe(left)" : "wipe(right)",
            EffectDirection.Right => leaves ? "wipe(right)" : "wipe(left)",
            _ => leaves ? "wipe(down)" : "wipe(up)",
        },
        SlideEffectKind.Fade or SlideEffectKind.GrowAndTurn or SlideEffectKind.Zoom or SlideEffectKind.FloatUp or SlideEffectKind.FloatDown or SlideEffectKind.Expand or SlideEffectKind.Swivel => "fade",
        _ => null,
    };

    static IEnumerable<XElement> Coming(Maker make, SlideEffectKind kind, EffectDirection way, bool leaves, long length, double amount)
    {
        if (!leaves)
            yield return make.Seen(true, kind == SlideEffectKind.Appear ? length - 1 : 0);
        string Here(string attribute) => attribute == "style.rotation" ? "0" : leaves ? attribute : "#" + attribute;
        var hold = leaves ? null : "hold";
        IEnumerable<XElement> Movements()
        {
            foreach (var (attribute, away) in Moved(kind, way, leaves))
            {
                // What goes away is counted from where it has got to, without the "#"; only what peeks out keeps it (measured).
                var (there, here) = (leaves && kind != SlideEffectKind.PeekIn ? away.Replace("#", "", StringComparison.Ordinal) : away, leaves && kind == SlideEffectKind.PeekIn ? "#" + attribute : Here(attribute));
                yield return make.Moves(attribute, kind == SlideEffectKind.PeekIn ? null : hold, kind is SlideEffectKind.FlyIn or SlideEffectKind.PeekIn, leaves ? [(0, here, null), (100000, there, null)] : [(0, there, null), (100000, here, null)]);
            }
            if (kind is SlideEffectKind.Swivel or SlideEffectKind.BasicSwivel)
            {
                // Five quarter turns: the side that turns goes as the sine does. On the way out PowerPoint writes it point by point.
                var (turns, stays) = way == EffectDirection.Vertical ? ("ppt_h", "ppt_w") : ("ppt_w", "ppt_h");
                var still = make.Moves(stays, hold, false, (0, Here(stays), null), (100000, Here(stays), null));
                var turning = !leaves ? make.Moves(turns, hold, false, (0, "0", $"#{turns}*sin(2.5*pi*$)"), (100000, "1", null)) : make.Moves(turns, hold, false, [.. Enumerable.Range(0, 21).Select(i =>
                {
                    var wide = Math.Round(Math.Cos(2.5 * Math.PI * i / 20), 2);
                    return (i * 5000, wide == 0 ? "0" : wide == 1 ? turns : wide == -1 ? "-" + turns : wide.ToString("0.00", CultureInfo.InvariantCulture) + "*" + turns, (string?)null);
                })]);
                var first = leaves ? kind == SlideEffectKind.Swivel : way != EffectDirection.Vertical;
                yield return first ? turning : still;
                yield return first ? still : turning;
            }
            if (kind == SlideEffectKind.Bounce)
            {
                // A ball that drops in from the side and bounces three times, each time half as fast (our own reckoning; PowerPoint's bounce flattens the object, too).
                const int Steps = 44;
                var fall = Steps / 2.75;
                var (sideways, height) = (new List<(int, string, string?)>(), new List<(int, string, string?)>());
                for (var i = 0; i <= Steps; i++)
                {
                    var t = (leaves ? Steps - i : i) / fall - 1;
                    var speed = 1.0;
                    while (t > speed && speed > 0.2)
                        (t, speed) = (t - speed, speed / 2);
                    var high = t <= 0 ? 1 - (t + 1) * (t + 1) : t * (speed - t);
                    var at = i * 100000 / Steps;
                    height.Add((at, high < 0.002 ? Here("ppt_y") : $"{Here("ppt_y")}-{(high / 3).ToString("0.000", CultureInfo.InvariantCulture)}", null));
                }
                sideways.Add((0, leaves ? "ppt_x" : "#ppt_x-0.25", null));
                sideways.Add((100000, leaves ? "ppt_x+0.25" : "#ppt_x", null));
                yield return make.Moves("ppt_x", hold, false, [.. sideways]);
                yield return make.Moves("ppt_y", hold, false, [.. height]);
                yield return make.Filter("fade", leaves, make.Time(null, make.Part(0.25), leaves ? length - make.Part(0.25) : 0));
            }
        }
        var filter = Through(kind, way, leaves, amount) is { } through ? make.Filter(through, leaves) : null;
        var early = kind is SlideEffectKind.FloatUp or SlideEffectKind.FloatDown or SlideEffectKind.Swivel;
        if (early && filter != null)
            yield return filter;
        var (count, seen) = (0, early || filter == null);
        foreach (var movement in Movements())
        {
            // A zoom out of the slide's middle grows, fades in and moves, in this order.
            if (count++ == 2 && kind == SlideEffectKind.Zoom && !seen)
            {
                seen = true;
                yield return filter!;
            }
            yield return movement;
        }
        if (!seen)
            yield return filter!;
        if (leaves)
            yield return make.Seen(false, length - 1);
    }

    static IEnumerable<XElement> Stressing(Maker make, SlideEffectKind kind, StyleColor color, double amount)
    {
        XElement To() => ShapeColors.Color(color);
        XElement Value() => new(P + "clrVal", To());
        XElement Half(string fill = "hold") => make.Time(fill, make.Part(0.5), null, true);
        switch (kind)
        {
            case SlideEffectKind.FillColor:
                return [make.Colors("fillcolor", make.Time(), To()), make.Set("fill.type", "solid", make.Time()), make.Set("fill.on", "true", make.Time())];
            case SlideEffectKind.LineColor:
                return [make.Colors("stroke.color", make.Time(), To()), make.Set("stroke.on", "true", make.Time())];
            case SlideEffectKind.FontColor:
                return [make.Colors("style.color", make.Time(), To())];
            case SlideEffectKind.ObjectColor:
                return [make.Colors("style.color", make.Time(), To()), make.Colors("fillcolor", make.Time(), To()), make.Set("fill.type", "solid", make.Time()), make.Set("fill.on", "true", make.Time())];
            case SlideEffectKind.ColorPulse:
                return [make.Colors("style.color", Half("remove"), To()), make.Colors("fillcolor", Half("remove"), To()), make.Set("fill.type", "solid", Half("remove")), make.Set("fill.on", "true", Half("remove"))];
            case SlideEffectKind.BrushColor:
                return [make.Set("style.color", Value(), make.Time()), make.Set("fillcolor", Value(), make.Time()), make.Set("fill.type", "solid", make.Time())];
            case SlideEffectKind.ColorWave:
                return [make.Set("style.color", Value(), Half()), make.Set("fillcolor", Value(), Half()), make.Set("fill.type", "solid", Half())];
            case SlideEffectKind.GrowWithColor:
                return [make.Colors("style.color", make.Time(), To()), make.Colors("fillcolor", make.Time(), To()), make.Set("fill.type", "solid", make.Time()), Larger()];
            case SlideEffectKind.FontSize:
                return [Larger()];
            case SlideEffectKind.GrowShrink:
                return [make.Scales(amount, make.Time())];
            case SlideEffectKind.Spin:
                return [make.Turns(amount, make.Time())];
            case SlideEffectKind.Transparency:
                var seen = Written(1 - amount);
                return [make.Set("style.opacity", seen, make.Time(null)), new XElement(P + "animEffect", new XAttribute("filter", "image"), new XAttribute("prLst", $"opacity: {seen}"), make.Behavior(make.Time(null), null, new XAttribute("rctx", "IE")))];
            case SlideEffectKind.BoldFlash:
                return
                [
                    new XElement(P + "anim", new XAttribute("calcmode", "discrete"), new XAttribute("valueType", "str"), make.Behavior(make.Time(), "style.fontWeight", new XAttribute("override", "childStyle")),
                        new XElement(P + "tavLst", new[] { (0, "normal"), (50000, "bold"), (60000, "normal"), (100000, "normal") }.Select(s => new XElement(P + "tav", new XAttribute("tm", s.Item1), new XElement(P + "val", new XElement(P + "strVal", new XAttribute("val", s.Item2))))))),
                ];
            case SlideEffectKind.BoldReveal:
                return [make.Set("style.fontWeight", "bold", make.Time(null))];
            case SlideEffectKind.Underline:
                return [make.Set("style.textDecorationUnderline", "true", make.Time())];
            case SlideEffectKind.Pulse:
                return [make.Filter("fade", true, make.Time(null, null, null, false, new XAttribute("tmFilter", "0, 0; .2, .5; .8, .5; 1, 0"))), make.Scales(1.05, Half())];
            case SlideEffectKind.Teeter:
                return [.. new[] { (120000, 0.1, 0.0), (-240000, 0.2, 0.2), (240000, 0.2, 0.4), (-240000, 0.2, 0.6), (120000, 0.2, 0.8) }.Select(s => make.Turns(s.Item1 / 60000.0, make.Time("hold", make.Part(s.Item2), s.Item3 == 0 ? 0 : make.Part(s.Item3))))];
            case SlideEffectKind.Wave:
                return
                [
                    make.Goes("M 0.0 0.0 L 0.0 -0.07213", make.Time("hold", make.Part(0.5), 0, true, new XAttribute("accel", 50000), new XAttribute("decel", 50000))),
                    .. new[] { 25, -25, -25, 25 }.Select((by, i) => make.Turns(by, make.Time("hold", make.Part(0.25), i == 0 ? 0 : make.Part(0.25 * i)))),
                ];
            default:
                var by = kind switch
                {
                    SlideEffectKind.ComplementaryColor => (7200000, 0, 0),
                    SlideEffectKind.ComplementaryColor2 => (-7200000, 0, 0),
                    SlideEffectKind.ContrastingColor => (10842353, 0, 0),
                    SlideEffectKind.Darken => (0, -12549, -25098),
                    SlideEffectKind.Desaturate => (0, -70588, 0),
                    _ => (0, 12549, 25098),
                };
                return [make.Colors("style.color", make.Time(), null, by), make.Colors("fillcolor", make.Time(), null, by), make.Colors("stroke.color", make.Time(), null, by), make.Set("fill.type", "solid", make.Time())];
        }

        XElement Larger() => new(P + "anim", new XAttribute("to", Written(amount == 0 ? 1.5 : amount)), new XAttribute("calcmode", "lin"), new XAttribute("valueType", "num"), make.Behavior(make.Time(), "style.fontSize", new XAttribute("override", "childStyle")));
    }

    /// <summary>What an effect is to be.</summary>
    public sealed record Wanted(SlideEffectKind Kind, SlideEffectClass Class)
    {
        public EffectDirection? Way { get; init; }
        /// <summary>In thousandths of a second; null for the usual length, less than 0 for as long as the slide shows.</summary>
        public long? Length { get; init; }
        public StyleColor? Color { get; init; }
        public double? Amount { get; init; }
        /// <summary>The way of a <see cref="SlideEffectKind.Path"/>, as the file writes it.</summary>
        public string? Path { get; init; }
    }

    /// <summary>Gives an effect the nodes of another kind, direction, length, color or amount. How and when it begins, and what it moves, stays.</summary>
    public void Make(XElement time, Wanted wanted, Func<XElement> target)
    {
        var leaves = wanted.Class == SlideEffectClass.Exit;
        var preset = Of(wanted.Kind, wanted.Class);
        var length = wanted.Length ?? preset?.Length ?? 2000;
        var ways = Ways(wanted.Kind, wanted.Class);
        var way = wanted.Way ?? ways.FirstOrDefault();
        var amount = wanted.Amount ?? UsualAmount(wanted.Kind) ?? 0;
        var make = new Maker(this, target, length);
        var nodes = (wanted.Kind == SlideEffectKind.Path ? [make.Goes(wanted.Path ?? "M 0 0 E", make.Time())]
            : preset!.Moves != 0 ? Coming(make, wanted.Kind, way, leaves, length, amount) : Stressing(make, wanted.Kind, wanted.Color ?? UsualColor(wanted.Kind) ?? StyleColor.FromTheme(5), amount)).ToList();
        time.SetAttributeValue("presetID", wanted.Kind == SlideEffectKind.Path ? 0 : preset!.Moves != 0 ? preset.Moves : preset.Stresses);
        time.SetAttributeValue("presetClass", wanted.Class switch { SlideEffectClass.Entrance => "entr", SlideEffectClass.Exit => "exit", SlideEffectClass.Path => "path", _ => "emph" });
        time.SetAttributeValue("presetSubtype", wanted.Kind switch
        {
            SlideEffectKind.Wheel => (int)amount,
            SlideEffectKind.FillColor or SlideEffectKind.FontColor or SlideEffectKind.FontSize or SlideEffectKind.LineColor => 2,
            _ => ways.Count > 0 ? Number(way, leaves) : 0,
        });
        time.SetAttributeValue("fill", wanted.Kind switch { SlideEffectKind.Transparency or SlideEffectKind.BoldReveal => null, SlideEffectKind.ColorPulse => "remove", _ => "hold" });
        Children(time).ReplaceNodes(nodes);
    }

    /// <summary>The letters an effect takes one after the other by itself: how long it waits for each (measured); null for one that takes the whole.</summary>
    static XElement? ByLetters(SlideEffectKind kind) => kind switch
    {
        SlideEffectKind.BoldReveal => new XElement(P + "iterate", new XAttribute("type", "lt"), new XElement(P + "tmAbs", new XAttribute("val", 25))),
        SlideEffectKind.BrushColor or SlideEffectKind.Underline => new XElement(P + "iterate", new XAttribute("type", "lt"), new XElement(P + "tmPct", new XAttribute("val", 4000))),
        SlideEffectKind.Wave or SlideEffectKind.ColorWave or SlideEffectKind.GrowWithColor => new XElement(P + "iterate", new XAttribute("type", "lt"), new XElement(P + "tmPct", new XAttribute("val", 10000))),
        _ => null,
    };
}
