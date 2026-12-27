using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>
/// The names both sides have for what moves on a page: PresentationML's effects with their numbers, attributes and filters,
/// and those of OpenDocument, which are SMIL's.
/// </summary>
static class OdfEffects
{
    /// <summary>The effects by their numbers in PowerPoint: what the programs that write OpenDocument call them.</summary>
    static readonly Dictionary<(string Class, int Number), string> named = new()
    {
        [("entr", 1)] = "appear", [("entr", 2)] = "fly-in", [("entr", 3)] = "venetian-blinds", [("entr", 4)] = "box", [("entr", 5)] = "checkerboard", [("entr", 6)] = "circle", [("entr", 7)] = "fly-in-slow", [("entr", 8)] = "diamond", [("entr", 9)] = "dissolve-in",
        [("entr", 10)] = "fade-in", [("entr", 11)] = "flash-once", [("entr", 12)] = "peek-in", [("entr", 13)] = "plus", [("entr", 14)] = "random-bars", [("entr", 15)] = "spiral-in", [("entr", 16)] = "split", [("entr", 17)] = "stretchy", [("entr", 18)] = "diagonal-squares",
        [("entr", 19)] = "swivel", [("entr", 20)] = "wedge", [("entr", 21)] = "wheel", [("entr", 22)] = "wipe", [("entr", 23)] = "zoom", [("entr", 24)] = "random", [("entr", 25)] = "boomerang", [("entr", 26)] = "bounce", [("entr", 27)] = "colored-lettering",
        [("entr", 28)] = "movie-credits", [("entr", 29)] = "ease-in", [("entr", 30)] = "float", [("entr", 31)] = "turn-and-grow", [("entr", 34)] = "breaks", [("entr", 35)] = "pinwheel", [("entr", 37)] = "rise-up", [("entr", 38)] = "falling-in", [("entr", 39)] = "thread",
        [("entr", 40)] = "unfold", [("entr", 41)] = "whip", [("entr", 42)] = "ascend", [("entr", 43)] = "center-revolve", [("entr", 45)] = "fade-in-and-swivel", [("entr", 47)] = "descend", [("entr", 48)] = "sling", [("entr", 49)] = "spin-in", [("entr", 50)] = "compress",
        [("entr", 51)] = "magnify", [("entr", 52)] = "curve-up", [("entr", 53)] = "fade-in-and-zoom", [("entr", 54)] = "glide", [("entr", 55)] = "expand", [("entr", 56)] = "flip", [("entr", 58)] = "fold",
        [("emph", 1)] = "fill-color", [("emph", 2)] = "font", [("emph", 3)] = "font-color", [("emph", 4)] = "font-size", [("emph", 5)] = "font-style", [("emph", 6)] = "grow-and-shrink", [("emph", 7)] = "line-color", [("emph", 8)] = "spin", [("emph", 9)] = "transparency",
        [("emph", 10)] = "bold-flash", [("emph", 14)] = "blast", [("emph", 15)] = "bold-reveal", [("emph", 16)] = "color-over-by-word", [("emph", 18)] = "reveal-underline", [("emph", 19)] = "color-blend", [("emph", 20)] = "color-over-by-letter", [("emph", 21)] = "complementary-color",
        [("emph", 22)] = "complementary-color-2", [("emph", 23)] = "contrasting-color", [("emph", 24)] = "darken", [("emph", 25)] = "desaturate", [("emph", 26)] = "flash-bulb", [("emph", 27)] = "flicker", [("emph", 28)] = "grow-with-color", [("emph", 30)] = "lighten",
        [("emph", 31)] = "style-emphasis", [("emph", 32)] = "teeter", [("emph", 33)] = "vertical-highlight", [("emph", 34)] = "wave", [("emph", 35)] = "blink", [("emph", 36)] = "shimmer",
        [("exit", 1)] = "disappear", [("exit", 2)] = "fly-out", [("exit", 3)] = "venetian-blinds", [("exit", 4)] = "box", [("exit", 5)] = "checkerboard", [("exit", 6)] = "circle", [("exit", 7)] = "crawl-out", [("exit", 8)] = "diamond", [("exit", 9)] = "dissolve",
        [("exit", 10)] = "fade-out", [("exit", 11)] = "flash-once", [("exit", 12)] = "peek-out", [("exit", 13)] = "plus", [("exit", 14)] = "random-bars", [("exit", 15)] = "spiral-out", [("exit", 16)] = "split", [("exit", 17)] = "collapse", [("exit", 18)] = "diagonal-squares",
        [("exit", 19)] = "swivel", [("exit", 20)] = "wedge", [("exit", 21)] = "wheel", [("exit", 22)] = "wipe", [("exit", 23)] = "zoom", [("exit", 24)] = "random", [("exit", 25)] = "boomerang", [("exit", 26)] = "bounce", [("exit", 27)] = "colored-lettering",
        [("exit", 28)] = "movie-credits", [("exit", 29)] = "ease-out", [("exit", 30)] = "float", [("exit", 31)] = "turn-and-grow", [("exit", 34)] = "breaks", [("exit", 35)] = "pinwheel", [("exit", 37)] = "sink-down", [("exit", 38)] = "swish", [("exit", 39)] = "thread",
        [("exit", 40)] = "unfold", [("exit", 41)] = "whip", [("exit", 42)] = "descend", [("exit", 43)] = "center-revolve", [("exit", 45)] = "fade-out-and-swivel", [("exit", 47)] = "ascend", [("exit", 48)] = "sling", [("exit", 49)] = "spin-out", [("exit", 50)] = "stretchy",
        [("exit", 51)] = "magnify", [("exit", 52)] = "curve-down", [("exit", 53)] = "fade-out-and-zoom", [("exit", 54)] = "glide", [("exit", 55)] = "contract", [("exit", 56)] = "flip", [("exit", 58)] = "fold",
    };

    static readonly Dictionary<string, int> numbered = named.ToDictionary(n => Prefix(n.Key.Class) + n.Value, n => n.Key.Number);

    /// <summary>The ways an effect may come from, by PowerPoint's numbers.</summary>
    static readonly (int Number, string Name)[] ways =
    [
        (1, "from-top"), (2, "from-right"), (4, "from-bottom"), (8, "from-left"), (3, "from-top-right"), (6, "from-bottom-right"), (9, "from-top-left"), (12, "from-bottom-left"), (5, "vertical"), (10, "horizontal"), (16, "in"), (32, "out"),
        (21, "vertical-in"), (26, "horizontal-in"), (37, "vertical-out"), (42, "horizontal-out"),
    ];

    static string Prefix(string kind) => kind switch { "entr" => "ooo-entrance-", "emph" => "ooo-emphasis-", "exit" => "ooo-exit-", _ => "ooo-motionpath-" };

    public static string? Class(string? said) => said switch { "entrance" => "entr", "exit" => "exit", "emphasis" => "emph", "motion-path" => "path", "ole-action" => "verb", "media-call" => "mediacall", _ => null };
    public static string? Class(string said, bool back) => !back ? null : said switch { "entr" => "entrance", "exit" => "exit", "emph" => "emphasis", "path" => "motion-path", "verb" => "ole-action", "mediacall" => "media-call", _ => null };

    /// <summary>An effect's number, by the number itself or the name LibreOffice gives it; null for one PowerPoint does not have.</summary>
    public static int? Number(string? said) => int.TryParse(said, NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : said != null && numbered.TryGetValue(said, out number) ? number : null;

    public static string Name(string kind, int number) => named.TryGetValue((kind, number), out var name) ? Prefix(kind) + name : number.ToString(CultureInfo.InvariantCulture);

    /// <summary>The number of the way an effect comes from ("from-bottom" is 4).</summary>
    public static int Way(string? said) => said == null ? 0 : int.TryParse(said, NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : Array.Find(ways, w => w.Name == said || w.Name == said.Replace("to-", "from-", StringComparison.Ordinal)).Number;

    public static string? Way(int number) => Array.Find(ways, w => w.Number == number).Name;

    /// <summary>The attributes effects change: SMIL's names, the ones PowerPoint writes for some, and PresentationML's.</summary>
    static readonly (string Smil, string? Other, string Office)[] attributes =
    [
        ("x", null, "ppt_x"), ("y", null, "ppt_y"), ("width", null, "ppt_w"), ("height", null, "ppt_h"), ("rotate", null, "style.rotation"), ("opacity", null, "style.opacity"), ("visibility", null, "style.visibility"),
        ("color", "charColor", "style.color"), ("fill-color", "fillColor", "fillcolor"), ("fill", null, "fill.type"), ("stroke", null, "stroke.on"), ("stroke-color", "lineColor", "stroke.color"),
        ("font-size", "charHeight", "style.fontSize"), ("font-weight", "charWeight", "style.fontWeight"), ("font-style", "charPosture", "style.fontStyle"), ("text-underline", "charUnderline", "style.textDecorationUnderline"), ("font-family", "charFontName", "style.fontFamily"),
        ("skewX", null, "xshear"), ("skewY", null, "yshear"), ("dim", null, "ppt_c"),
    ];

    public static string? Attribute(string? smil) => Array.Find(attributes, a => a.Smil == smil || a.Other == smil && smil != null).Office;

    public static string? Smil(string? office) => office switch { "ppt_r" or "r" => "rotate", "fill.color" => "fill-color", "fill.on" => "fill", _ => Array.Find(attributes, a => string.Equals(a.Office, office, StringComparison.OrdinalIgnoreCase)).Smil };

    /// <summary>The filters by which a shape appears: SMIL's kind, its subtype and whether it runs backwards, and PresentationML's.</summary>
    static readonly (string Type, string? Subtype, bool Back, string Filter)[] filters =
    [
        ("barWipe", "leftToRight", false, "wipe(left)"), ("barWipe", "leftToRight", true, "wipe(right)"), ("barWipe", "topToBottom", false, "wipe(up)"), ("barWipe", "topToBottom", true, "wipe(down)"),
        ("slideWipe", "fromLeft", false, "slide(fromLeft)"), ("slideWipe", "fromRight", false, "slide(fromRight)"), ("slideWipe", "fromTop", false, "slide(fromTop)"), ("slideWipe", "fromBottom", false, "slide(fromBottom)"),
        ("blindsWipe", "horizontal", false, "blinds(horizontal)"), ("blindsWipe", "vertical", false, "blinds(vertical)"), ("checkerBoardWipe", "across", false, "checkerboard(across)"), ("checkerBoardWipe", "down", false, "checkerboard(down)"),
        ("dissolve", null, false, "dissolve"), ("fade", "crossfade", false, "fade"), ("randomBarWipe", "horizontal", false, "randombar(horizontal)"), ("randomBarWipe", "vertical", false, "randombar(vertical)"),
        ("barnDoorWipe", "vertical", true, "barn(inVertical)"), ("barnDoorWipe", "vertical", false, "barn(outVertical)"), ("barnDoorWipe", "horizontal", true, "barn(inHorizontal)"), ("barnDoorWipe", "horizontal", false, "barn(outHorizontal)"),
        ("irisWipe", "rectangle", true, "box(in)"), ("irisWipe", "rectangle", false, "box(out)"), ("irisWipe", "diamond", true, "diamond(in)"), ("irisWipe", "diamond", false, "diamond(out)"), ("ellipseWipe", "circle", true, "circle(in)"), ("ellipseWipe", "circle", false, "circle(out)"),
        ("fourBoxWipe", "cornersOut", true, "plus(in)"), ("fourBoxWipe", "cornersOut", false, "plus(out)"), ("fanWipe", "centerTop", false, "wedge"), ("clockWipe", "clockwiseTwelve", false, "wheel(1)"), ("pinWheelWipe", "twoBladeVertical", false, "wheel(2)"),
        ("pinWheelWipe", "threeBlade", false, "wheel(3)"), ("pinWheelWipe", "fourBlade", false, "wheel(4)"), ("pinWheelWipe", "eightBlade", false, "wheel(8)"),
        ("waterfallWipe", "horizontalRight", false, "strips(downLeft)"), ("waterfallWipe", "horizontalRight", true, "strips(upRight)"), ("waterfallWipe", "horizontalLeft", false, "strips(downRight)"), ("waterfallWipe", "horizontalLeft", true, "strips(upLeft)"),
    ];

    /// <summary>The filter of PresentationML a transition of SMIL is as an effect.</summary>
    /// <param name="wiping">Whether a shape said to slide is meant to be wiped, as PowerPoint writes it.</param>
    public static string Filter(string? type, string? subtype, bool back, bool wiping)
    {
        if (type == "slideWipe" && wiping)
            return subtype switch { "fromLeft" => "wipe(left)", "fromRight" => "wipe(right)", "fromTop" => "wipe(up)", _ => "wipe(down)" };
        var said = Array.Find(filters, f => f.Type == type && (f.Subtype == subtype || f.Subtype == null) && f.Back == back).Filter ?? Array.Find(filters, f => f.Type == type && f.Subtype == subtype).Filter ?? Array.Find(filters, f => f.Type == type).Filter;
        return said ?? (type is "pinWheelWipe" or "singleSweepWipe" ? "wheel(1)" : type is "starWipe" ? "plus(in)" : "fade");
    }

    public static (string Type, string? Subtype, bool Back)? Filter(string filter) => Array.Find(filters, f => f.Filter == filter) is { Type: { } type } found ? (type, found.Subtype, found.Back) : null;
}

/// <summary>The effects of one page: SMIL's nodes as the time nodes of PresentationML.</summary>
sealed partial class OdfTimeline(OdfDocument document, OfficeParts parts, string part, IReadOnlyDictionary<string, uint> shapes, IReadOnlyDictionary<string, (uint Shape, int Paragraph)> paragraphs)
{
    static readonly XNamespace P = Ns.P, A = Ns.A, Smil = OdfNs.Smil, Anim = OdfNs.Animation, Pres = OdfNs.Presentation;

    int last;
    readonly bool byOffice = document.ByOffice;

    /// <summary>The shapes with text that move as a whole, with the group of effects of each.</summary>
    readonly SortedSet<(uint Shape, int Group, bool Parts)> built = [];

    /// <summary>What comes after an effect (it is dimmed or hidden), by the effect's name.</summary>
    ILookup<string, XElement> after = Array.Empty<XElement>().ToLookup(_ => "");

    static string? Said(XElement node, XName name) => (string?)node.Attribute(name);
    XAttribute Next() => new("id", ++last);

    /// <summary>A film or sound of the page.</summary>
    /// <param name="Volume">How loud it is, in PowerPoint's thousandths of a percent.</param>
    public sealed record Medium(uint Shape, bool Sound, bool Loops, bool Mute, int Volume);

    /// <summary>The films and sounds of the page: PowerPoint plays those alone that its timing knows.</summary>
    public IReadOnlyList<Medium> Media { get; init; } = [];

    /// <summary>A loudness in decibels as PowerPoint counts it, whose usual one is the file's own.</summary>
    public static int Volume(double decibels) => (int)Math.Clamp(Math.Round(80000 * Math.Pow(10, decibels / 20) / 5000) * 5000, 0, 100000);

    /// <summary>And back, in whole decibels.</summary>
    public static double Decibels(double volume) => volume < 1000 ? -40 : Math.Round(20 * Math.Log10(volume / 80000));

    /// <summary>The timing of a slide; null where nothing on the page moves.</summary>
    public XElement? Make(XElement? root)
    {
        root ??= new XElement(Anim + "par");
        after = root.Descendants().Where(e => e.Attribute(Pres + "master-element") != null).ToLookup(e => Said(e, Pres + "master-element")!, StringComparer.Ordinal);
        var top = new XElement(P + "cTn", Next(), new XAttribute("dur", "indefinite"), new XAttribute("restart", "never"), new XAttribute("nodeType", "tmRoot"));
        var made = root.Elements(Anim + "seq").Select(Sequence).Where(s => s != null).ToList();
        made.AddRange(Media.Select(m => new XElement(P + (m.Sound ? "audio" : "video"), new XElement(P + "cMediaNode", new XAttribute("vol", m.Volume), m.Mute ? new XAttribute("mute", 1) : null,
            new XElement(P + "cTn", Next(), m.Loops ? new XAttribute("repeatCount", "indefinite") : null, new XAttribute("fill", "hold"), new XAttribute("display", 0), new XElement(P + "stCondLst", new XElement(P + "cond", new XAttribute("delay", "indefinite"))),
                m.Sound ? new XElement(P + "endCondLst", new XElement(P + "cond", new XAttribute("evt", "onStopAudio"), new XAttribute("delay", 0), new XElement(P + "tgtEl", new XElement(P + "sldTgt")))) : null),
            new XElement(P + "tgtEl", new XElement(P + "spTgt", new XAttribute("spid", m.Shape)))))));
        if (made.Count == 0)
            return null;
        top.Add(new XElement(P + "childTnLst", made));
        return new XElement(P + "timing", new XElement(P + "tnLst", new XElement(P + "par", top)),
            built.Count == 0 ? null : new XElement(P + "bldLst", built.Select(b => new XElement(P + "bldP", new XAttribute("spid", b.Shape), new XAttribute("grpId", b.Group), b.Parts ? new XAttribute("build", "p") : null))));
    }

    /// <summary>The main sequence, or one that a click on a shape begins.</summary>
    XElement? Sequence(XElement sequence)
    {
        var main = Said(sequence, Pres + "node-type") != "interactive-sequence";
        var trigger = main ? null : (Said(sequence, Smil + "begin") ?? sequence.Elements().Select(e => Said(e, Smil + "begin")).FirstOrDefault()) is { } begin && begin.EndsWith(".click", StringComparison.Ordinal) && shapes.TryGetValue(begin[..^6], out var clicked) ? clicked : (uint?)null;
        if (!main && trigger == null)
            return null;
        XElement Condition(string when, XElement target) => new(P + "cond", new XAttribute("evt", when), new XAttribute("delay", 0), new XElement(P + "tgtEl", target));
        XElement Clicked() => new(P + "spTgt", new XAttribute("spid", trigger!));
        var cTn = main ? new XElement(P + "cTn", Next(), new XAttribute("dur", "indefinite"), new XAttribute("nodeType", "mainSeq"))
            : new XElement(P + "cTn", Next(), new XAttribute("restart", "whenNotActive"), new XAttribute("fill", "hold"), new XAttribute("evtFilter", "cancelBubble"), new XAttribute("nodeType", "interactiveSeq"),
                new XElement(P + "stCondLst", Condition("onClick", Clicked())), new XElement(P + "endSync", new XAttribute("evt", "end"), new XAttribute("delay", 0), new XElement(P + "rtn", new XAttribute("val", "all"))));
        var number = last;
        var children = new XElement(P + "childTnLst");
        foreach (var step in sequence.Elements().Where(e => e.Name.Namespace == Anim))
        {
            if (Node(step, null) is not { } made)
                continue;
            // The first steps of a page that wait for no click begin with it.
            var waits = Said(step, Smil + "begin") is null or "next" or "indefinite";
            if (main && made.Element(P + "cTn")?.Element(P + "stCondLst") is { } starts)
                starts.ReplaceNodes(new XElement(P + "cond", new XAttribute("delay", "indefinite")), waits || children.HasElements ? null : new XElement(P + "cond", new XAttribute("evt", "onBegin"), new XAttribute("delay", 0), new XElement(P + "tn", new XAttribute("val", number))));
            else if (!main && made.Element(P + "cTn")?.Element(P + "stCondLst") is { } begins)
                begins.ReplaceNodes(new XElement(P + "cond", new XAttribute("delay", 0)));
            children.Add(made);
        }
        if (!children.HasElements)
            return null;
        cTn.Add(children);
        return new XElement(P + "seq", new XAttribute("concurrent", 1), new XAttribute("nextAc", "seek"), cTn,
            main ? new XElement(P + "prevCondLst", Condition("onPrev", new XElement(P + "sldTgt"))) : null, new XElement(P + "nextCondLst", main ? Condition("onNext", new XElement(P + "sldTgt")) : Condition("onClick", Clicked())));
    }

    /// <summary>One node with those within it; null for one that does nothing here.</summary>
    /// <param name="target">What the node around it works on.</param>
    XElement? Node(XElement node, string? target)
    {
        target = Said(node, Smil + "targetElement") ?? target;
        switch (node.Name.LocalName)
        {
            case "par" or "seq" or "iterate" or "excl":
                return Container(node, target);
            case "set":
            {
                var name = Said(node, Smil + "attributeName");
                return Said(node, Smil + "to") is { } to && Behavior(node, target, null, OdfEffects.Attribute(name)) is { } common ? new XElement(P + "set", common, new XElement(P + "to", Value(name is "stroke" or "text-underline" or "charUnderline" ? to is "none" or "false" ? "false" : "true" : to, colors: name))) : null;
            }
            case "animate":
                return Animated(node, target);
            case "animateTransform":
                return Said(node, OdfNs.Svg + "type") switch
                {
                    "rotate" => Turned(node, target),
                    "scale" when Behavior(node, target, null, "") is { } common => new XElement(P + "animScale", common, Scaled("by", Said(node, Smil + "by")), Scaled("from", Said(node, Smil + "from")), Scaled("to", Said(node, Smil + "to"))),
                    _ => null,
                };
            case "animateMotion":
                return Said(node, OdfNs.Svg + "path") is { Length: > 0 } path && Behavior(node, target, null, "ppt_x", "ppt_y") is { } moved
                    ? new XElement(P + "animMotion", new XAttribute("origin", "layout"), new XAttribute("path", Way(path)), new XAttribute("pathEditMode", "relative"), new XAttribute("ptsTypes", ""), moved) : null;
            case "animateColor":
                return Colored(node, target);
            case "transitionFilter":
                return Behavior(node, target, null) is { } shown ? new XElement(P + "animEffect", new XAttribute("transition", Said(node, Smil + "mode") == "out" ? "out" : "in"),
                    new XAttribute("filter", OdfEffects.Filter(Said(node, Smil + "type"), Said(node, Smil + "subtype"), Said(node, Smil + "direction") == "reverse", byOffice)), shown) : null;
            case "command":
                return Behavior(node, target, null) is { } called && Command(node) is { } command ? new XElement(P + "cmd", new XAttribute("type", "call"), new XAttribute("cmd", command), called) : null;
            default:
                return null;
        }
    }

    static string? Command(XElement node)
    {
        var from = node.Elements(Anim + "param").Where(p => Said(p, Anim + "name") == "media-time").Select(p => OdfUnits.Seconds(Said(p, Anim + "value"))).FirstOrDefault() ?? 0;
        return Said(node, Anim + "command") switch { "play" => $"playFrom({from.ToString("0.0##", CultureInfo.InvariantCulture)})", "toggle-pause" => "togglePause", "pause" => "pause", "resume" => "resume", "stop" => "stop", _ => null };
    }

    XElement? Container(XElement node, string? target)
    {
        var cTn = new XElement(P + "cTn", Next());
        var kind = OdfEffects.Class(Said(node, Pres + "preset-class"));
        var type = Said(node, Pres + "node-type") switch { "on-click" => "clickEffect", "with-previous" => "withEffect", "after-previous" => "afterEffect", _ => null };
        if (kind != null)
        {
            var number = OdfEffects.Number(Said(node, Pres + "preset-id"));
            cTn.Add(number != null ? new XAttribute("presetID", number) : null, new XAttribute("presetClass", kind), new XAttribute("presetSubtype", OdfEffects.Way(Said(node, Pres + "preset-sub-type"))));
        }
        Timed(node, cTn);
        cTn.SetAttributeValue("nodeType", type);
        cTn.Add(new XElement(P + "stCondLst", Begins(Said(node, Smil + "begin"))));
        if (node.Name.LocalName == "iterate")
        {
            var every = Interval(Said(node, Anim + "iterate-interval")) is > 0 and var apart ? apart : 0.1;
            cTn.Add(new XElement(P + "iterate", new XAttribute("type", Said(node, Anim + "iterate-type") switch { "by-letter" => "lt", "by-word" => "wd", _ => "el" }), new XElement(P + "tmAbs", new XAttribute("val", Milliseconds(every)))));
        }
        var children = new XElement(P + "childTnLst", node.Elements().Where(e => e.Name.Namespace == Anim && e.Attribute(Pres + "master-element") == null).Select(e => Node(e, target)));
        if (!children.HasElements)
            return null;
        cTn.Add(children);
        if (type != null)
        {
            var group = OdfUnits.Whole(Said(node, Pres + "group-id")) ?? 0;
            var moved = children.Descendants(P + "spTgt").FirstOrDefault();
            if (type != "mediacall" && moved != null && moved.Element(P + "bg") == null && (uint?)moved.Attribute("spid") is { } shape)
            {
                // Each shape's effects are numbered in the groups they were put on it.
                while (built.Contains((shape, group, moved.HasElements)) && !moved.HasElements)
                    group++;
                built.Add((shape, group, moved.HasElements));
                cTn.SetAttributeValue("grpId", group);
            }
            var end = (Said(node, OdfNs.Xml + "id") ?? Said(node, Anim + "id")) is { } name ? after[name].Select(a => After(a, target, node, (int)cTn.Attribute("id")!)).Where(a => a != null).ToList() : [];
            end.AddRange(node.Elements(Anim + "audio").Select(a => Sound(a, (int)cTn.Attribute("id")!)));
            if (end.Any(e => e != null))
                cTn.Add(new XElement(P + "subTnLst", end));
        }
        Ordered(cTn);
        return new XElement(P + "par", cTn);
    }

    /// <summary>The attributes of a time node in the order PowerPoint has them.</summary>
    static void Ordered(XElement cTn)
    {
        string[] order = ["id", "presetID", "presetClass", "presetSubtype", "dur", "repeatCount", "repeatDur", "spd", "accel", "decel", "autoRev", "restart", "fill", "syncBehavior", "tmFilter", "evtFilter", "display", "masterRel", "bldLvl", "grpId", "afterEffect", "nodeType"];
        var all = cTn.Attributes().OrderBy(a => Array.IndexOf(order, a.Name.LocalName)).ToList();
        cTn.RemoveAttributes();
        cTn.Add(all);
    }

    /// <summary>What happens to a shape once its effect is over: it takes one color, or goes away.</summary>
    XElement? After(XElement node, string? target, XElement effect, int number)
    {
        var name = Said(node, Smil + "attributeName");
        target = Said(node, Smil + "targetElement") ?? target;
        if (Behavior(node, target, "1", name == "dim" ? "ppt_c" : OdfEffects.Attribute(name)) is not { } common || Said(node, Smil + "to") is not { } to)
            return null;
        common.SetAttributeValue("override", "childStyle");
        var cTn = common.Element(P + "cTn")!;
        cTn.Elements().Remove();
        cTn.SetAttributeValue("fill", "hold");
        cTn.SetAttributeValue("display", 0);
        // What waits for the next click stands among what that one brings.
        var next = Said(node, Smil + "begin") is "next" or "indefinite" || name == "dim" || node.Parent != effect.Parent;
        cTn.SetAttributeValue("masterRel", next ? "nextClick" : "sameClick");
        if (!next)
            cTn.Add(new XElement(P + "stCondLst", new XElement(P + "cond", new XAttribute("evt", "end"), new XAttribute("delay", 0), new XElement(P + "tn", new XAttribute("val", number)))));
        cTn.SetAttributeValue("afterEffect", 1);
        Ordered(cTn);
        return name == "dim" ? new XElement(P + "animClr", new XAttribute("clrSpc", "rgb"), new XAttribute("dir", "cw"), common, new XElement(P + "to", Color(to))) : new XElement(P + "set", common, new XElement(P + "to", Value(to, name)));
    }

    /// <summary>The sound an effect comes with, where the file holds it.</summary>
    XElement? Sound(XElement node, int effect)
    {
        if (document.Bytes(node) is not { Length: > 0 } bytes)
            return null;
        var href = Said(node, OdfNs.XLink + "href") ?? "sound.wav";
        var ending = Path.GetExtension(href).TrimStart('.').ToLowerInvariant() is { Length: > 0 and < 6 } known ? known : "wav";
        var relation = parts.Relate(part, "audio", parts.Media(bytes, "audio", ending, "audio/" + ending));
        return new XElement(P + "audio", new XElement(P + "cMediaNode", new XElement(P + "cTn", Next(), new XAttribute("display", 0), new XAttribute("masterRel", "sameClick"),
                new XElement(P + "stCondLst", new XElement(P + "cond", new XAttribute("evt", "begin"), new XAttribute("delay", 0), new XElement(P + "tn", new XAttribute("val", effect)))),
                new XElement(P + "endCondLst", new XElement(P + "cond", new XAttribute("evt", "onStopAudio"), new XAttribute("delay", 0), new XElement(P + "tgtEl", new XElement(P + "sldTgt"))))),
            new XElement(P + "tgtEl", new XElement(P + "sndTgt", new XAttribute(Ns.R + "embed", relation), new XAttribute("name", Path.GetFileName(href))))));
    }

    /// <summary>What all effects on a shape say: when, on what and on which attributes (p:cBhvr); null where the shape is none of the page.</summary>
    XElement? Behavior(XElement node, string? target, string? duration, params string?[] names)
    {
        if (Target(target, Said(node, Anim + "sub-item")) is not { } aimed || names.Any(n => n == null))
            return null;
        var cTn = new XElement(P + "cTn", Next());
        Timed(node, cTn);
        if (duration != null || cTn.Attribute("dur") == null)
            cTn.SetAttributeValue("dur", duration ?? "1");
        if (Said(node, Smil + "begin") is { } begin)
            cTn.Add(new XElement(P + "stCondLst", Begins(begin)));
        Ordered(cTn);
        var said = names.Where(n => n!.Length > 0).Select(n => new XElement(P + "attrName", n)).ToList();
        return new XElement(P + "cBhvr", Said(node, Smil + "additive") is { } additive ? new XAttribute("additive", additive == "sum" ? "sum" : "repl") : names.Any(n => n is "ppt_x" or "ppt_y") && names.Length == 1 ? new XAttribute("additive", "base") : null,
            Said(node, Smil + "accumulate") == "sum" ? new XAttribute("accumulate", "always") : null, cTn, new XElement(P + "tgtEl", aimed), said.Count > 0 ? new XElement(P + "attrNameLst", said) : null);
    }

    XElement? Target(string? name, string? item)
    {
        if (name == null)
            return null;
        if (paragraphs.TryGetValue(name, out var paragraph) && paragraph.Shape > 0)
            return new XElement(P + "spTgt", new XAttribute("spid", paragraph.Shape), new XElement(P + "txEl", new XElement(P + "pRg", new XAttribute("st", paragraph.Paragraph), new XAttribute("end", paragraph.Paragraph))));
        return shapes.TryGetValue(name, out var shape) ? new XElement(P + "spTgt", new XAttribute("spid", shape), item == "background" ? new XElement(P + "bg") : null) : null;
    }

    /// <summary>What SMIL says of a node's time.</summary>
    static void Timed(XElement node, XElement cTn)
    {
        void Set(string name, object? value) => cTn.SetAttributeValue(name, value);
        // A share of the time, which PowerPoint writes in percent.
        long? Share(string name) => OdfUnits.Number(Said(node, Smil + name)) is { } share and > 0 ? (long)Math.Round(Math.Clamp(share > 1 ? share / 100 : share, 0, 1) * 100000) : null;
        Set("dur", Said(node, Smil + "dur") switch { null or "media" => null, "indefinite" => "indefinite", var said => OdfUnits.Seconds(said) is { } seconds ? Math.Max(1, Milliseconds(seconds)) : null });
        Set("repeatCount", Said(node, Smil + "repeatCount") switch { null => null, "indefinite" => "indefinite", var said => OdfUnits.Number(said) is { } times and > 0 ? (long)Math.Round(times * 1000) : null });
        Set("repeatDur", Said(node, Smil + "repeatDur") switch { null => null, "indefinite" => "indefinite", var said => OdfUnits.Seconds(said) is { } seconds ? Milliseconds(seconds) : null });
        Set("accel", Share("accelerate"));
        Set("decel", Share("decelerate"));
        Set("autoRev", Said(node, Smil + "autoReverse") == "true" ? 1 : null);
        Set("restart", Said(node, Smil + "restart") is "always" or "whenNotActive" or "never" ? Said(node, Smil + "restart") : null);
        Set("fill", Said(node, Smil + "fill") is "remove" or "freeze" or "hold" or "transition" ? Said(node, Smil + "fill") : null);
    }

    static long Milliseconds(double seconds) => (long)Math.Round(Math.Clamp(seconds, 0, 1e6) * 1000);

    /// <summary>When a node begins: after a time, at the next click, or with another shape's.</summary>
    IEnumerable<XElement> Begins(string? said)
    {
        foreach (var one in (said ?? "0s").Split(';', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries).DefaultIfEmpty("0s"))
        {
            if (one is "next" or "indefinite")
                yield return new XElement(P + "cond", new XAttribute("delay", "indefinite"));
            else if (one.EndsWith(".click", StringComparison.Ordinal) && shapes.TryGetValue(one[..^6], out var shape))
                yield return new XElement(P + "cond", new XAttribute("evt", "onClick"), new XAttribute("delay", 0), new XElement(P + "tgtEl", new XElement(P + "spTgt", new XAttribute("spid", shape))));
            else
                yield return new XElement(P + "cond", new XAttribute("delay", Milliseconds(OdfUnits.Seconds(one[(one.LastIndexOf('+') + 1)..]) ?? 0)));
        }
    }

    static double? Interval(string? said)
    {
        if (said?.StartsWith('P') != true)
            return OdfUnits.Seconds(said);
        try
        {
            return XmlConvert.ToTimeSpan(said).TotalSeconds;
        }
        catch (FormatException)
        {
            return null;
        }
    }

    XElement? Animated(XElement node, string? target)
    {
        var name = Said(node, Smil + "attributeName");
        var values = Said(node, Smil + "values") is { Length: > 0 } list ? list.Split(';') : null;
        // A turn by an angle is one of its own.
        if (name == "rotate" && values == null)
            return Turned(node, target);
        if (OdfEffects.Attribute(name) is not { } attribute || Behavior(node, target, null, attribute) is not { } common)
            return null;
        var words = attribute is "style.visibility" or "style.fontWeight" or "style.fontStyle" or "style.fontFamily" or "style.textDecorationUnderline" or "fill.type" or "stroke.on";
        var colors = attribute is "style.color" or "fillcolor" or "stroke.color" or "ppt_c";
        var result = new XElement(P + "anim", Said(node, Smil + "by") is { } by ? new XAttribute("by", Expression(by)) : null, Said(node, Smil + "from") is { } from ? new XAttribute("from", Expression(from)) : null, Said(node, Smil + "to") is { } to ? new XAttribute("to", Expression(to)) : null,
            new XAttribute("calcmode", Said(node, Smil + "calcMode") == "discrete" || words ? "discrete" : "lin"), new XAttribute("valueType", colors ? "clr" : words ? "str" : "num"), common);
        if (values == null)
            return result.Attribute("by") != null || result.Attribute("to") != null ? result : null;
        var times = (Said(node, Smil + "keyTimes") ?? "").Split(';').Select(OdfUnits.Number).ToArray();
        var formula = Said(node, Anim + "formula") is { Length: > 0 } said ? Expression(said) : null;
        result.Add(new XElement(P + "tavLst", values.Select((value, i) => new XElement(P + "tav",
            new XAttribute("tm", (long)Math.Round(Math.Clamp((times.Length == values.Length ? times[i] : null) ?? (values.Length > 1 ? (double)i / (values.Length - 1) : 0), 0, 1) * 100000)),
            i == 0 && formula != null ? new XAttribute("fmla", formula) : null, new XElement(P + "val", Value(value, name))))));
        return result;
    }

    XElement? Turned(XElement node, string? target)
    {
        if (Behavior(node, target, null, "r") is not { } common)
            return null;
        XAttribute? Angle(string name) => OdfUnits.Number(Said(node, Smil + name)) is { } degrees ? new XAttribute(name, (long)Math.Round(degrees * 60000)) : null;
        return new XElement(P + "animRot", Angle("by"), Angle("from"), Angle("to"), common);
    }

    static XElement? Scaled(string name, string? said)
    {
        var values = OdfPath.Points(said?.Trim('(', ')') is { } bare ? bare.Contains(',', StringComparison.Ordinal) ? bare : bare + "," + bare : null);
        if (values is not [var (x, y), ..])
            return null;
        long Share(double value) => (long)Math.Round((value > 20 ? value / 100 : value) * 100000);
        return new XElement(P + name, new XAttribute("x", Share(x)), new XAttribute("y", Share(y)));
    }

    XElement? Colored(XElement node, string? target)
    {
        if (OdfEffects.Attribute(Said(node, Smil + "attributeName")) is not { } attribute || Behavior(node, target, null, attribute) is not { } common)
            return null;
        var values = Said(node, Smil + "values")?.Split(';');
        XElement? Part(string name, string? said)
        {
            if (said == null)
                return null;
            if (HslValue().Match(said) is { Success: true } hsl)
            {
                double Number(int group) => OdfUnits.Number(hsl.Groups[group].Value) ?? 0;
                // How far to go in hue, saturation and lightness.
                return name == "by" ? new XElement(P + "by", new XElement(P + "hsl", new XAttribute("h", (long)Math.Round(Number(1) * 60000)), new XAttribute("s", (long)Math.Round(Number(2) * 1000)), new XAttribute("l", (long)Math.Round(Number(3) * 1000)))) : null;
            }
            if (Color(said) is not { } color)
                return null;
            return name != "by" ? new XElement(P + name, color) : (string)color.Attribute("val")! is var rgb ? new XElement(P + "by", new XElement(P + "rgb", new XAttribute("r", Share(rgb, 0)), new XAttribute("g", Share(rgb, 2)), new XAttribute("b", Share(rgb, 4)))) : null;
        }
        static long Share(string rgb, int at) => (long)Math.Round(int.Parse(rgb.AsSpan(at, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture) * 100000 / 255.0);
        var result = new XElement(P + "animClr", new XAttribute("clrSpc", Said(node, Anim + "color-interpolation") == "hsl" ? "hsl" : "rgb"), new XAttribute("dir", Said(node, Anim + "color-interpolation-direction") == "counter-clockwise" ? "ccw" : "cw"), common,
            Part("by", Said(node, Smil + "by")), Part("from", Said(node, Smil + "from") ?? (values?.Length > 1 ? values[0] : null)), Part("to", Said(node, Smil + "to") ?? values?[^1]));
        return result.Elements().Count() > 1 ? result : null;
    }

    [GeneratedRegex(@"hsl\(\s*([-\d.]+)\s*,\s*([-\d.]+)%?\s*,\s*([-\d.]+)%?\s*\)")]
    private static partial Regex HslValue();

    static XElement? Color(string said) => OdfUnits.Color(said.Split(' ')[0]) is { } rgb ? new XElement(A + "srgbClr", new XAttribute("val", rgb)) : null;

    /// <summary>A value an attribute takes: a color, a number or an expression.</summary>
    XElement Value(string said, string? colors)
    {
        if (colors is "color" or "charColor" or "fill-color" or "fillColor" or "stroke-color" or "lineColor" or "dim" && Color(said) is { } color)
            return new XElement(P + "clrVal", color);
        var value = Expression(byOffice && CommaNumber().IsMatch(said) ? said.Replace(',', '.') : said.Trim());
        return double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out _) && colors is not ("font-weight" or "charWeight") ? new XElement(P + "fltVal", new XAttribute("val", value)) : new XElement(P + "strVal", new XAttribute("val", value));
    }

    /// <summary>A number with the comma PowerPoint writes where its Windows does.</summary>
    [GeneratedRegex(@"^\s*-?\d*,\d+\s*$")]
    private static partial Regex CommaNumber();

    /// <summary>An expression with the names PowerPoint has for a shape's place and size.</summary>
    static string Expression(string said) => PlaceName().Replace(said, m => m.Value switch { "x" => "#ppt_x", "y" => "#ppt_y", "width" => "#ppt_w", _ => "#ppt_h" });

    [GeneratedRegex(@"(?<![\w#.])(?:x|y|width|height)(?![\w(])")]
    private static partial Regex PlaceName();

    /// <summary>A way to move along as PowerPoint writes it: lines and curves from place to place, in shares of the slide.</summary>
    static string Way(string path)
    {
        if (!path.Any(c => char.IsAsciiLetter(c) && !"MLCZE".Contains(c, StringComparison.Ordinal)))
            return path;
        var result = new StringBuilder();
        foreach (var (step, points) in OdfPath.Svg(path).Parts.SelectMany(p => p.Steps))
        {
            result.Append(result.Length > 0 ? " " : "").Append(step switch { OdfPath.Step.Move => "M", OdfPath.Step.Line => "L", OdfPath.Step.Curve => "C", _ => "Z" });
            foreach (var point in points)
                result.Append(' ').Append(Math.Round(point, 5).ToString("0.#####", CultureInfo.InvariantCulture));
        }
        return result.ToString();
    }
}
