using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Pptx;

namespace FreeSlate.Odf;

/// <summary>
/// The effects of one slide: the time nodes of PresentationML as the nodes OpenDocument took from SMIL. The effects have the names
/// LibreOffice knows them by, their times are said in seconds.
/// </summary>
/// <param name="name">What a shape is called on the page, or one of its paragraphs, by the shape's number and the paragraph's place; null for one that is not there.</param>
/// <param name="sound">Where a sound of the slide lies in the new file, by its relationship.</param>
/// <param name="prefix">What stands before the names of the effects others speak of.</param>
sealed partial class OdfTimelineWriter(ColorContext colors, Func<string, int?, string?> name, Func<string?, string?> sound, string prefix)
{
    static readonly XNamespace P = Ns.P;

    static XName Anim(string name) => OdfNs.Animation + name;
    static XName Smil(string name) => OdfNs.Smil + name;
    static XName Presentation(string name) => OdfNs.Presentation + name;

    static string Seconds(double milliseconds) => OdfUnits.Text(milliseconds / 1000, 3) + "s";

    /// <summary>The shapes whose parts come one by one, which move as a whole here: with the first of their parts.</summary>
    readonly HashSet<string> whole = new(StringComparer.Ordinal);

    /// <summary>What comes right after an effect, by the effect.</summary>
    readonly List<(XElement Effect, XElement After)> beside = [];

    /// <summary>What waits for the click after an effect.</summary>
    readonly List<XElement> waiting = [];

    int named;

    /// <summary>The sequences of a slide's timing: the one every click goes on with, and those that begin with a click on a shape.</summary>
    public List<XElement> Make(XElement timing)
    {
        var result = new List<XElement>();
        foreach (var node in timing.Element(P + "tnLst")?.Element(P + "par")?.Element(P + "cTn")?.Element(P + "childTnLst")?.Elements(P + "seq") ?? [])
        {
            if (node.Element(P + "cTn") is { } cTn && Sequence(cTn) is { } made)
                result.Add(made);
        }
        foreach (var (effect, after) in beside)
            effect.AddAfterSelf(after);
        return result;
    }

    XElement? Sequence(XElement cTn)
    {
        var main = cTn.Str("nodeType") != "interactiveSeq";
        var trigger = main ? null : cTn.Element(P + "stCondLst")?.Elements(P + "cond").Where(c => c.Str("evt") == "onClick").Select(c => Target(c.Element(P + "tgtEl"))?.Name).FirstOrDefault(n => n != null);
        // What begins when a film reaches a mark has nothing to begin with here.
        if (!main && trigger == null)
            return null;
        XElement Step(bool atOnce, params object?[] content) => new(Anim("par"), new XAttribute(Smil("begin"), !main ? trigger + ".click" : atOnce ? "0s" : "next"), content);
        XElement Due() => new(Anim("par"), new XAttribute(Smil("begin"), "0s"), waiting);
        waiting.Clear();
        var steps = new List<XElement>();
        foreach (var step in cTn.Element(P + "childTnLst")?.Elements() ?? [])
        {
            var due = waiting.Count > 0 ? Due() : null;
            var before = waiting.Count;
            if (Node(step) is not { } made)
                continue;
            waiting.RemoveRange(0, before);
            var first = step.Element(P + "cTn")?.Element(P + "stCondLst")?.Elements(P + "cond").Any(c => c.Str("evt") == "onBegin") == true;
            made.Attribute(Smil("begin"))?.Remove();
            made.Add(Step(first).Attributes(), due);
            steps.Add(made);
        }
        if (waiting.Count > 0)
            steps.Add(Step(false, Due()));
        waiting.Clear();
        if (steps.Count == 0)
            return null;
        return new XElement(Anim("seq"), new XAttribute(Presentation("node-type"), main ? "main-sequence" : "interactive-sequence"), main ? null : new XAttribute(Smil("begin"), trigger + ".click"), steps);
    }

    /// <summary>One node with those within it; null for one that does nothing here.</summary>
    XElement? Node(XElement node)
    {
        switch (node.Name.LocalName)
        {
            case "par" or "seq" or "excl":
                return Container(node);
            case "set":
                // Whether a shape is filled goes along with how it is.
                if (Said(node) == "fill.on" && node.Parent?.Elements(P + "set").Any(s => Said(s) == "fill.type") == true)
                    return null;
                return Said(node) is { } set && OdfEffects.Smil(set) is { } changed && Value(node.Element(P + "to")) is { } to
                    ? Behavior("set", node, changed, new XAttribute(Smil("to"), changed is "stroke" or "text-underline" || set == "fill.on" ? to is "false" or "0" ? "none" : "solid" : to)) : null;
            case "anim":
                return Animated(node);
            case "animRot":
                // PowerPoint knows a turn only as an attribute that changes.
                XAttribute? Angle(string what) => node.Long(what) is { } angle ? new XAttribute(Smil(what), OdfUnits.Text(angle / 60000.0)) : null;
                return Behavior("animate", node, "rotate", Angle("by"), Angle("from"), Angle("to"));
            case "animScale":
                XAttribute? Size(string what) => node.Element(P + what) is { } size ? new XAttribute(Smil(what), OdfUnits.Text((size.Long("x") ?? 100000) / 100000.0) + "," + OdfUnits.Text((size.Long("y") ?? 100000) / 100000.0)) : null;
                return Behavior("animateTransform", node, "transform", new XAttribute(OdfNs.Svg + "type", "scale"), Size("by"), Size("from"), Size("to"));
            case "animMotion":
                return Way(node) is { } way ? Behavior("animateMotion", node, null, new XAttribute(OdfNs.Svg + "path", way)) : null;
            case "animClr":
                return Colored(node);
            case "animEffect":
                return Filtered(node);
            case "cmd":
                return Command(node);
            default:
                return null;
        }
    }

    /// <summary>The attribute a behavior changes, by its name in PresentationML.</summary>
    static string? Said(XElement node) => node.Element(P + "cBhvr")?.Element(P + "attrNameLst")?.Element(P + "attrName")?.Value.Trim();

    XElement? Container(XElement node)
    {
        if (node.Element(P + "cTn") is not { } cTn)
            return null;
        var kind = OdfEffects.Class(cTn.Str("presetClass") ?? "", back: true);
        if (kind != null && node.Descendants(P + "spTgt").FirstOrDefault(t => t.Element(P + "graphicEl") != null || t.Element(P + "oleChartEl") != null) is { } part && !whole.Add(part.Str("spid") + kind))
            return null;
        var children = cTn.Element(P + "childTnLst")?.Elements().Select(Node).OfType<XElement>().ToList() ?? [];
        if (children.Count == 0)
            return null;
        var iterate = cTn.Element(P + "iterate");
        var result = new XElement(Anim(iterate != null ? "iterate" : node.Name.LocalName == "seq" ? "seq" : "par"));
        Timed(cTn, result);
        if (kind != null)
        {
            var (number, way) = (cTn.Int("presetID") ?? 0, cTn.Int("presetSubtype") ?? 0);
            result.Add(cTn.Str("nodeType") switch { "clickEffect" => "on-click", "withEffect" => "with-previous", "afterEffect" => "after-previous", _ => null } is { } when ? new XAttribute(Presentation("node-type"), when) : null,
                new XAttribute(Presentation("preset-class"), kind), number > 0 ? new XAttribute(Presentation("preset-id"), OdfEffects.Name(cTn.Str("presetClass")!, number)) : null,
                way != 0 ? new XAttribute(Presentation("preset-sub-type"), OdfEffects.Way(way) ?? way.ToString(CultureInfo.InvariantCulture)) : null, cTn.Int("grpId") is > 0 and var group ? new XAttribute(Presentation("group-id"), group) : null);
        }
        if (iterate != null)
        {
            var every = iterate.Element(P + "tmAbs")?.Long("val") ?? (iterate.Element(P + "tmPct")?.Long("val") ?? 10000) / 100000.0 * Length(cTn);
            result.Add(node.Descendants(P + "tgtEl").Select(Target).FirstOrDefault(t => t != null) is { } moved ? new object?[] { new XAttribute(Smil("targetElement"), moved.Name), moved.Item != null ? new XAttribute(Anim("sub-item"), moved.Item) : null } : null,
                new XAttribute(Anim("iterate-type"), iterate.Str("type") switch { "lt" => "by-letter", "wd" => "by-word", _ => "by-paragraph" }),
                new XAttribute(Anim("iterate-interval"), XmlConvert.ToString(TimeSpan.FromMilliseconds(Math.Clamp(every, 0, 1e8)))));
        }
        result.Add(children);
        foreach (var after in cTn.Element(P + "subTnLst")?.Elements() ?? [])
            After(after, cTn, result);
        return result;
    }

    /// <summary>How long a node takes from its beginning on, in milliseconds.</summary>
    static double Length(XElement? cTn)
    {
        var inner = cTn?.Element(P + "childTnLst")?.Elements().Select(e => Length(e.Element(P + "cTn") ?? e.Element(P + "cBhvr")?.Element(P + "cTn"))).DefaultIfEmpty(0).Max() ?? 0;
        var begins = cTn?.Element(P + "stCondLst")?.Element(P + "cond")?.Long("delay") ?? 0;
        return Math.Max(inner, cTn?.Long("dur") ?? 0) * (cTn?.Bool("autoRev") == true ? 2 : 1) + (cTn?.Str("presetClass") != null ? 0 : begins);
    }

    /// <summary>What happens to a shape once its effect is over, or a sound with it.</summary>
    void After(XElement node, XElement cTn, XElement effect)
    {
        if (node.Name.LocalName == "audio")
        {
            if (sound(node.Descendants(P + "sndTgt").FirstOrDefault()?.Attribute(Ns.R + "embed")?.Value) is { } href)
                effect.Add(new XElement(Anim("audio"), OdfOutput.Link(href).Where(a => a.Name.LocalName == "href")));
            return;
        }
        var color = node.Name.LocalName == "animClr" ? Color(node.Element(P + "to")) : null;
        if (color == null && Said(node) != "style.visibility" || Target(node.Element(P + "cBhvr")?.Element(P + "tgtEl")) is not var (called, item))
            return;
        if (effect.Attribute(OdfNs.Xml + "id") is null)
        {
            var id = prefix + (++named).ToString(CultureInfo.InvariantCulture);
            effect.Add(new XAttribute(OdfNs.Xml + "id", id), new XAttribute(Anim("id"), id));
        }
        var next = node.Descendants(P + "cTn").FirstOrDefault().Str("masterRel") == "nextClick";
        var made = new XElement(Anim(color != null ? "animateColor" : "set"), new XAttribute(Presentation("master-element"), effect.Attribute(OdfNs.Xml + "id")!.Value),
            new XAttribute(Smil("begin"), next ? "0s" : Seconds(Length(cTn) + Delay(cTn))), new XAttribute(Smil("dur"), "0.001s"), new XAttribute(Smil("fill"), "hold"), new XAttribute(Smil("targetElement"), called),
            item != null ? new XAttribute(Anim("sub-item"), item) : null, new XAttribute(Smil("attributeName"), color != null ? "dim" : "visibility"), new XAttribute(Smil("to"), color ?? "hidden"));
        if (next)
            waiting.Add(made);
        else
            beside.Add((effect, made));
    }

    static double Delay(XElement cTn) => cTn.Element(P + "stCondLst")?.Element(P + "cond")?.Long("delay") ?? 0;

    /// <summary>What an effect works on: the name it has on the page, and which part of a shape is meant.</summary>
    (string Name, string? Item)? Target(XElement? tgtEl)
    {
        if (tgtEl?.Element(P + "inkTgt").Str("spid") is { } ink)
            return name(ink, null) is { } drawn ? (drawn, null) : null;
        if (tgtEl?.Element(P + "spTgt") is not { } shape || shape.Str("spid") is not { } id)
            return null;
        if (shape.Element(P + "txEl")?.Element(P + "pRg") is { } range && name(id, range.Int("st") ?? 0) is { } paragraph)
            return (paragraph, null);
        return name(id, null) is { } called ? (called, shape.Element(P + "bg") != null ? "background" : shape.Element(P + "txEl") != null ? "text" : null) : null;
    }

    /// <summary>A node that changes a shape: when, how long, on what, and which of its attributes; null where the shape is not on the page.</summary>
    XElement? Behavior(string kind, XElement node, string? attribute, params XObject?[] more)
    {
        if (node.Element(P + "cBhvr") is not { } common || Target(common.Element(P + "tgtEl")) is not var (called, item))
            return null;
        var result = new XElement(Anim(kind));
        Timed(common.Element(P + "cTn"), result);
        result.Add(new XAttribute(Smil("targetElement"), called), item != null ? new XAttribute(Anim("sub-item"), item) : null, attribute != null ? new XAttribute(Smil("attributeName"), attribute) : null,
            common.Str("additive") switch { "sum" => new XAttribute(Smil("additive"), "sum"), "repl" => new XAttribute(Smil("additive"), "replace"), _ => null },
            common.Str("accumulate") == "always" ? new XAttribute(Smil("accumulate"), "sum") : null, more);
        return result;
    }

    /// <summary>What a node says of its time, as SMIL says it.</summary>
    void Timed(XElement? cTn, XElement to)
    {
        if (cTn == null)
            return;
        void Set(string what, string? value)
        {
            if (value != null)
                to.Add(new XAttribute(Smil(what), value));
        }
        string? Time(string what) => cTn.Str(what) == "indefinite" ? "indefinite" : cTn.Long(what) is { } said ? Seconds(said) : null;
        string? Share(string what) => cTn.Long(what) is > 0 and var said ? OdfUnits.Text(Math.Min(said, 100000) / 100000.0) : null;
        var begins = cTn.Element(P + "stCondLst")?.Elements(P + "cond").Select(Begins).Where(b => b != null).ToList() ?? [];
        Set("begin", begins.Count > 0 ? string.Join(";", begins) : null);
        Set("dur", Time("dur"));
        Set("repeatCount", cTn.Str("repeatCount") == "indefinite" ? "indefinite" : cTn.Long("repeatCount") is { } times ? OdfUnits.Text(times / 1000.0) : null);
        Set("repeatDur", Time("repeatDur"));
        Set("accelerate", Share("accel"));
        Set("decelerate", Share("decel"));
        Set("autoReverse", cTn.Bool("autoRev") == true ? "true" : null);
        Set("restart", cTn.Str("restart"));
        Set("fill", cTn.Str("fill"));
    }

    string? Begins(XElement cond) => cond.Str("evt") switch
    {
        "onClick" => Target(cond.Element(P + "tgtEl")) is { } clicked ? clicked.Name + ".click" : null,
        null => cond.Str("delay") == "indefinite" ? "indefinite" : Seconds(cond.Long("delay") ?? 0),
        _ => null,
    };

    XElement? Animated(XElement node)
    {
        if (Said(node) is not { } attribute || OdfEffects.Smil(attribute) is not { } changed)
            return null;
        XAttribute? One(string what) => node.Str(what) is { } said ? new XAttribute(Smil(what), Expression(said)) : null;
        var steps = node.Element(P + "tavLst")?.Elements(P + "tav").Select(t => (At: t.Long("tm"), Formula: t.Str("fmla"), Value: Value(t.Element(P + "val")))).Where(t => t.At != null && t.Value != null).ToList() ?? [];
        var formula = steps.Select(s => s.Formula).FirstOrDefault(f => f is { Length: > 0 });
        if (steps.Count == 0 && node.Str("by") == null && node.Str("to") == null)
            return null;
        return Behavior("animate", node, changed, One("by"), One("from"), One("to"), steps.Count > 0 ? new XAttribute(Smil("values"), string.Join(";", steps.Select(s => s.Value))) : null,
            steps.Count > 0 ? new XAttribute(Smil("keyTimes"), string.Join(";", steps.Select(s => OdfUnits.Text(s.At!.Value / 100000.0)))) : null, formula != null ? new XAttribute(Anim("formula"), Expression(formula)) : null,
            node.Str("calcmode") == "discrete" ? new XAttribute(Smil("calcMode"), "discrete") : null);
    }

    /// <summary>The way a shape goes, without the sign PowerPoint ends it with.</summary>
    static string? Way(XElement node)
    {
        if (node.Str("path") is { Length: > 0 } path)
            return path.Replace("E", "", StringComparison.Ordinal).Trim();
        static string Point(XElement point) => OdfUnits.Text((point.Long("x") ?? 0) / 100000.0) + " " + OdfUnits.Text((point.Long("y") ?? 0) / 100000.0);
        var from = node.Element(P + "from") is { } start ? Point(start) : "0 0";
        return (node.Element(P + "to") ?? node.Element(P + "by")) is { } end ? "M " + from + " L " + Point(end) : null;
    }

    XElement? Colored(XElement node)
    {
        if (Said(node) is not { } attribute || OdfEffects.Smil(attribute) is not { } changed)
            return null;
        XAttribute? One(string what)
        {
            if (node.Element(P + what) is not { } said)
                return null;
            string Share(string part, double whole) => OdfUnits.Text((said.Element(P + "hsl").Long(part) ?? 0) / whole);
            if (said.Element(P + "hsl") != null)
                return new XAttribute(Smil(what), $"hsl({Share("h", 60000)},{Share("s", 1000)}%,{Share("l", 1000)}%)");
            if (said.Element(P + "rgb") is { } parts)
            {
                string Part(string of) => ((int)Math.Round(Math.Clamp((parts.Long(of) ?? 0) / 100000.0, 0, 1) * 255)).ToString("x2", CultureInfo.InvariantCulture);
                return new XAttribute(Smil(what), "#" + Part("r") + Part("g") + Part("b"));
            }
            return Color(said) is { } color ? new XAttribute(Smil(what), color) : null;
        }
        return Behavior("animateColor", node, changed, One("by"), One("from"), One("to"), new XAttribute(Anim("color-interpolation"), node.Str("clrSpc") == "hsl" ? "hsl" : "rgb"),
            new XAttribute(Anim("color-interpolation-direction"), node.Str("dir") == "ccw" ? "counter-clockwise" : "clockwise"));
    }

    XElement? Filtered(XElement node)
    {
        // Browsers were told so of a translucent shape, which PowerPoint sets besides.
        if (node.Str("filter") is not { Length: > 0 } filter || filter.StartsWith("image", StringComparison.Ordinal))
            return null;
        var (type, subtype, back) = OdfEffects.Filter(filter.Split(';')[0].Trim()) ?? ("fade", "crossfade", false);
        return Behavior("transitionFilter", node, null, new XAttribute(Smil("type"), type), subtype != null ? new XAttribute(Smil("subtype"), subtype) : null, back ? new XAttribute(Smil("direction"), "reverse") : null,
            node.Str("transition") == "out" ? new XAttribute(Smil("mode"), "out") : null);
    }

    XElement? Command(XElement node)
    {
        var said = node.Str("cmd") ?? "";
        static XElement Parameter(string name, string value) => new(Anim("param"), new XAttribute(Anim("name"), name), new XAttribute(Anim("value"), value));
        var (command, parameter) = node.Str("type") == "verb" ? ("verb", Parameter("verb", said)) : PlayFrom().Match(said) is { Success: true } from ? ("play", from.Groups[1].Value.Trim('0', '.').Length > 0 ? Parameter("media-time", from.Groups[1].Value) : null)
            : said switch { "play" => ("play", null), "togglePause" => ("toggle-pause", null), "stop" => ("stop", null), "pause" => ("pause", null), "resume" => ("resume", null), _ => ((string?)null, (XElement?)null) };
        return command != null ? Behavior("command", node, null, new XAttribute(Anim("command"), command), parameter) : null;
    }

    [GeneratedRegex(@"^playFrom\(\s*([\d.]*)\s*\)$")]
    private static partial Regex PlayFrom();

    /// <summary>A value an attribute takes: a color, a number, a word or an expression.</summary>
    string? Value(XElement? holder) => holder?.Elements().FirstOrDefault() is { } value ? value.Name.LocalName == "clrVal" ? Color(value) : value.Str("val") is { } said ? value.Name.LocalName == "strVal" ? Expression(said) : said : null : null;

    string? Color(XElement? holder) => colors.ResolveChild(holder)?.ToHex();

    /// <summary>An expression with the names SMIL has for a shape's place and size.</summary>
    static string Expression(string said) => PlaceName().Replace(said, m => m.Groups[1].Value switch { "ppt_x" => "x", "ppt_y" => "y", "ppt_w" => "width", _ => "height" });

    [GeneratedRegex(@"#?\b(ppt_[xywh])\b")]
    private static partial Regex PlaceName();
}
