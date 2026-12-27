using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Odf;

// How slides come, and what moves on them.
sealed partial class OdpWriter
{
    static readonly XNamespace P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";

    static XName Smil(string name) => OdfNs.Smil + name;

    /// <summary>What a page is called by its transition.</summary>
    static string PageId(int number) => "page" + number.ToString(CultureInfo.InvariantCulture);

    /// <summary>What says a slide's transition: the kind SMIL has for it and what color it passes; null for one that just comes.</summary>
    static List<XAttribute>? Kind(XElement effect)
    {
        var (dir, vertical) = (effect.Str("dir"), effect.Str("dir") == "vert" || effect.Str("orient") == "vert");
        // From where a page comes that goes this way.
        string From(string otherwise) => dir switch
        {
            "l" => "fromRight", "r" => "fromLeft", "u" => "fromBottom", "d" => "fromTop", "lu" => "fromBottomRight", "ru" => "fromBottomLeft", "ld" => "fromTopRight", "rd" => "fromTopLeft", _ => otherwise,
        };
        const string Black = "#000000";
        var thruBlack = effect.Bool("thruBlk") == true;
        (string Type, string? Subtype, bool Back, string? Color)? said = effect.Name.LocalName switch
        {
            "blinds" => ("blindsWipe", vertical ? "vertical" : "horizontal", false, null),
            "checker" => ("checkerBoardWipe", vertical ? "down" : "across", false, null),
            "circle" => ("ellipseWipe", "circle", false, null),
            "comb" => ("pushWipe", vertical ? "combVertical" : "combHorizontal", false, null),
            "cover" => ("slideWipe", From("fromRight"), false, null),
            "cut" => thruBlack ? ("barWipe", "fadeOverColor", false, Black) : null,
            "diamond" => ("irisWipe", "diamond", false, null),
            "dissolve" => ("dissolve", null, false, null),
            "fade" => thruBlack ? ("fade", "fadeOverColor", false, Black) : ("fade", "crossfade", false, null),
            "newsflash" => ("zoom", "rotateIn", false, null),
            "plus" => ("fourBoxWipe", "cornersOut", false, null),
            "pull" => ("slideWipe", From("fromRight"), true, null),
            "push" => ("pushWipe", From("fromRight"), false, null),
            "random" => ("random", null, false, null),
            "randomBar" => ("randomBarWipe", vertical ? "vertical" : "horizontal", false, null),
            "split" => ("barnDoorWipe", vertical ? "vertical" : "horizontal", dir == "in", null),
            "strips" => dir switch { "ld" => ("waterfallWipe", "horizontalRight", false, null), "ru" => ("waterfallWipe", "horizontalRight", true, null), "rd" => ("waterfallWipe", "horizontalLeft", false, null), _ => ("waterfallWipe", "horizontalLeft", true, null) },
            "wedge" => ("fanWipe", "centerTop", false, null),
            "wheel" => ("pinWheelWipe", (effect.Int("spokes") ?? 4) switch { 1 => "oneBlade", 2 => "twoBladeVertical", 3 => "threeBlade", 8 => "eightBlade", _ => "fourBlade" }, false, null),
            "wipe" => ("barWipe", dir is "u" or "d" ? "topToBottom" : "leftToRight", dir is not ("r" or "d"), null),
            "zoom" => ("irisWipe", "rectangle", dir == "in", null),
            // The ones PowerPoint has had since 2010, as those of LibreOffice that look alike.
            "vortex" => ("miscShapeWipe", "vertical", false, null),
            "ripple" => ("miscShapeWipe", "horizontal", false, null),
            "glitter" => ("miscShapeWipe", "diamond", false, null),
            "honeycomb" => ("miscShapeWipe", "heart", false, null),
            "switch" => ("miscShapeWipe", "bottomRight", false, null),
            "flip" => ("miscShapeWipe", "topToBottom", false, null),
            "prism" => ("miscShapeWipe", effect.Bool("isInverted") == true ? "cornersIn" : "cornersOut", false, null),
            "doors" or "window" => ("barnDoorWipe", vertical ? "horizontal" : "vertical", effect.Name.LocalName == "window" && dir == "in", null),
            "flash" => ("fade", "fadeOverColor", false, "#ffffff"),
            "gallery" or "conveyor" or "ferris" or "pan" => ("pushWipe", From("fromRight"), false, null),
            "reveal" => ("fade", "fadeOverColor", false, Black),
            "shred" => ("dissolve", null, false, null),
            "wheelReverse" => ("pinWheelWipe", "oneBlade", true, null),
            "flythrough" or "warp" => ("irisWipe", "rectangle", dir == "out", null),
            "prstTrans" => effect.Str("prst") switch { "fallOver" or "airplane" => ("miscShapeWipe", "leftToRight", false, null), "curtains" => ("barnDoorWipe", "vertical", false, null), "fracture" or "crush" => ("dissolve", null, false, null), _ => ("fade", "crossfade", false, null) },
            _ => ("fade", "crossfade", false, null),
        };
        if (said is not var (type, subtype, back, color))
            return null;
        var result = new List<XAttribute> { new(Smil("type"), type) };
        if (subtype != null)
            result.Add(new XAttribute(Smil("subtype"), subtype));
        if (back)
            result.Add(new XAttribute(Smil("direction"), "reverse"));
        if (color != null)
            result.Add(new XAttribute(Smil("fadeColor"), color));
        return result;
    }

    static XElement? Effect(XElement transition) => transition.Elements().FirstOrDefault(e => e.Name.LocalName is not ("sndAc" or "extLst"));

    /// <summary>What the style of a slide says of how it comes and goes; null for a slide that says nothing of it.</summary>
    IEnumerable<XObject>? Transition(XElement? slide, string part)
    {
        if (slide?.Element(Ns.P + "transition") is not { } transition)
            return null;
        var result = new List<XObject>();
        if (transition.Long("advTm") is { } after)
        {
            result.Add(new XAttribute(Presentation("transition-type"), "automatic"));
            result.Add(new XAttribute(Presentation("duration"), System.Xml.XmlConvert.ToString(TimeSpan.FromMilliseconds(Math.Clamp(after, 0, 1e10)))));
        }
        result.Add(new XAttribute(Presentation("transition-speed"), transition.Str("spd") switch { "slow" => "slow", "med" => "medium", _ => "fast" }));
        if (Effect(transition) is { } effect && Kind(effect) is { } kind)
            result.AddRange(kind);
        // The ones OpenDocument has no word for say besides which they are.
        if (Effect(transition) is { } newer && newer.Name.Namespace != Ns.P)
            result.Add(new XElement(newer.Name, newer.Attributes().Where(a => !a.IsNamespaceDeclaration)));
        if (Heard(transition, part) is { } sound)
            result.Add(new XElement(Presentation("sound"), OdfOutput.Link(sound, embedded: false), new XAttribute(OdfNs.XLink + "show", "new"), new XAttribute(OdfNs.XLink + "actuate", "onRequest")));
        return result;
    }

    /// <summary>The sound a transition begins with, where it lies in the new file.</summary>
    string? Heard(XElement transition, string part) => Sound(part, transition.Element(Ns.P + "sndAc")?.Element(Ns.P + "stSnd")?.Element(Ns.P + "snd")?.Attribute(Ns.R + "embed")?.Value);

    string? Sound(string part, string? relation) => relation is { Length: > 0 } && context.Package.Relationship(part, relation) is { External: false, Target: var target } && context.Package.Exists(target) ? shapes.Kept(target) : null;

    /// <summary>What moves on a slide: how long the slide itself takes to come, and its effects one after the other; null for nothing.</summary>
    /// <param name="written">The page's shapes as they were written: only what is there can move.</param>
    XElement? Timing(XElement? slide, OdfShapeWriter.Sheet sheet, IEnumerable<XElement> written, int number)
    {
        XElement? coming = null;
        if (slide?.Element(Ns.P + "transition") is { } transition)
        {
            var kind = Effect(transition) is { } effect ? Kind(effect) : null;
            var lasts = transition.Attribute(P14 + "dur") is { } said && double.TryParse(said.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var time) ? time : transition.Str("spd") switch { "slow" => 1000, "med" => 750, _ => 500 };
            var sound = Heard(transition, sheet.Part);
            if (kind != null || sound != null)
            {
                coming = new XElement(OdfNs.Animation + "par", new XAttribute(Smil("begin"), PageId(number) + ".begin"),
                    kind != null ? new XElement(OdfNs.Animation + "transitionFilter", new XAttribute(Smil("dur"), OdfUnits.Text(lasts / 1000, 3) + "s"), kind) : null,
                    sound != null ? new XElement(OdfNs.Animation + "audio", new XAttribute(OdfNs.XLink + "href", sound)) : null);
            }
        }
        var sequences = new List<XElement>();
        if (slide?.Element(Ns.P + "timing") is { } timing)
        {
            var there = written.SelectMany(e => e.DescendantsAndSelf()).Attributes(OdfNs.Xml + "id").Select(a => a.Value).ToHashSet(StringComparer.Ordinal);
            sequences = new OdfTimelineWriter(sheet.Slide.Colors, (shape, paragraph) => sheet.Name(shape) is { } name && (paragraph is { } at ? OdfShapeWriter.Paragraph(name, at) : name) is var called && there.Contains(called) ? called : null,
                relation => Sound(sheet.Part, relation), "e" + number.ToString(CultureInfo.InvariantCulture) + "_").Make(timing);
        }
        return coming == null && sequences.Count == 0 ? null : new XElement(OdfNs.Animation + "par", new XAttribute(Presentation("node-type"), "timing-root"), coming, sequences);
    }
}
