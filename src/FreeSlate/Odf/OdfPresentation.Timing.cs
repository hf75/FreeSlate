using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>How slides come and what moves on them: transitions and effects.</summary>
sealed partial class OdfPresentation
{
    /// <summary>The transition a page's style says; null for none.</summary>
    static XElement? Transition(Sheet sheet)
    {
        string? Said(string name) => sheet.Look[OdfNs.Presentation + name];
        string? Smil(string name) => sheet.Look[OdfNs.Smil + name];
        var (type, subtype, back) = (Smil("type") ?? "", Smil("subtype") ?? "", Smil("direction") == "reverse");
        XElement Named(string name, string? attribute = null, string? value = null, string? second = null, string? other = null) =>
            new(P + name, attribute != null && value != null ? new XAttribute(attribute, value) : null, second != null && other != null ? new XAttribute(second, other) : null);
        // From where a page is pushed in, as the direction it moves to.
        static string? Way(string from) => from switch { "fromTop" => "d", "fromLeft" => "r", "fromBottom" => "u", "fromTopLeft" => "rd", "fromTopRight" => "ld", "fromBottomLeft" => "ru", "fromBottomRight" => "lu", _ => null };
        var kind = type switch
        {
            "barWipe" when subtype == "fadeOverColor" => Named("cut", "thruBlk", "1"),
            "barWipe" => Named("wipe", "dir", subtype == "topToBottom" ? back ? "u" : "d" : back ? null : "r"),
            "boxWipe" => Named("wipe", "dir", "r"),
            "fourBoxWipe" => Named("plus"),
            "starWipe" when subtype == "fourPoint" => Named("plus"),
            "barnDoorWipe" => Named("split", "orient", subtype == "vertical" ? "vert" : null, "dir", back ? "in" : null),
            "irisWipe" => subtype == "diamond" ? Named("diamond") : Named("zoom", "dir", back ? "in" : null),
            "ellipseWipe" or "eyeWipe" or "roundRectWipe" => Named("circle"),
            "clockWipe" or "singleSweepWipe" => Named("wheel", "spokes", "1"),
            "pinWheelWipe" => Named("wheel", "spokes", subtype switch { "oneBlade" => "1", "twoBladeVertical" or "twoBladeHorizontal" => "2", "threeBlade" => "3", "eightBlade" => "8", _ => "4" }),
            "fanWipe" or "doubleFanWipe" => Named("wedge"),
            "pushWipe" when subtype.StartsWith("comb", StringComparison.Ordinal) => Named("comb", "dir", subtype == "combVertical" ? "vert" : null),
            "pushWipe" => Named("push", "dir", Way(subtype)),
            "slideWipe" => Named(back ? "pull" : "cover", "dir", Way(subtype)),
            "fade" => Named("fade", "thruBlk", subtype is "fadeOverColor" or "fadeFromColor" or "fadeToColor" ? "1" : null),
            "randomBarWipe" => Named("randomBar", "dir", subtype == "vertical" ? "vert" : null),
            "checkerBoardWipe" => Named("checker", "dir", subtype == "down" ? "vert" : null),
            "blindsWipe" => Named("blinds", "dir", subtype == "vertical" ? "vert" : null),
            "waterfallWipe" => Named("strips", "dir", (subtype, back) switch { ("horizontalRight", false) => "ld", ("horizontalRight", true) => "ru", ("horizontalLeft", true) => null, _ => "rd" }),
            "dissolve" => Named("dissolve"),
            "random" => Named("random"),
            "zoom" => Named("newsflash"),
            "miscShapeWipe" => Newer(subtype),
            "" => Old(Said("transition-style")),
            _ => Named("fade"),
        };
        var after = Said("transition-type") == "automatic" ? OdfUnits.Seconds(Said("duration")) ?? 0 : (double?)null;
        if (kind == null && after == null)
            return null;
        var result = new XElement(P + "transition", new XAttribute("spd", Said("transition-speed") switch { "fast" => "fast", "medium" => "med", _ => "slow" }), after != null ? new XAttribute("advTm", (long)Math.Round(after.Value * 1000)) : null, kind);
        XNamespace p14 = "http://schemas.microsoft.com/office/powerpoint/2010/main", mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        if (kind?.Name.Namespace != p14)
            return result;
        var plain = new XElement(result);
        plain.Element(kind.Name)!.ReplaceWith(new XElement(P + "fade"));
        return new XElement(mc + "AlternateContent", new XAttribute(XNamespace.Xmlns + "mc", mc.NamespaceName), new XElement(mc + "Choice", new XAttribute(XNamespace.Xmlns + "p14", p14.NamespaceName), new XAttribute("Requires", "p14"), result), new XElement(mc + "Fallback", plain));
    }

    /// <summary>LibreOffice's transitions in three dimensions as the newer ones of PowerPoint that look alike.</summary>
    static XElement? Newer(string subtype)
    {
        XNamespace p14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
        return subtype switch
        {
            // Turned over, a cube from outside and from inside, falling tiles, a page that falls, one that turns over, ripples, honeycombs.
            "leftToRight" or "topToBottom" => new XElement(p14 + "flip", new XAttribute("dir", "r")),
            "cornersOut" => new XElement(p14 + "prism"),
            "cornersIn" => new XElement(p14 + "prism", new XAttribute("isInverted", 1)),
            "horizontal" => new XElement(p14 + "glitter", new XAttribute("pattern", "hexagon")),
            "diamond" => new XElement(p14 + "ripple"),
            "vertical" => new XElement(p14 + "vortex"),
            _ => new XElement(P + "fade"),
        };
    }

    /// <summary>The names transitions had before OpenDocument took those of SMIL, which PowerPoint still writes for some.</summary>
    static XElement? Old(string? style) => style switch
    {
        null or "none" => null,
        "horizontal-checkerboard" => new XElement(P + "checker"),
        "vertical-checkerboard" => new XElement(P + "checker", new XAttribute("dir", "vert")),
        "horizontal-lines" => new XElement(P + "randomBar"),
        "vertical-lines" => new XElement(P + "randomBar", new XAttribute("dir", "vert")),
        "dissolve" => new XElement(P + "dissolve"),
        "random" => new XElement(P + "random"),
        "horizontal-stripes" => new XElement(P + "blinds"),
        "vertical-stripes" => new XElement(P + "blinds", new XAttribute("dir", "vert")),
        "fade-from-left" => new XElement(P + "wipe", new XAttribute("dir", "r")),
        "fade-from-top" => new XElement(P + "wipe", new XAttribute("dir", "d")),
        "fade-from-right" => new XElement(P + "wipe"),
        "fade-from-bottom" => new XElement(P + "wipe", new XAttribute("dir", "u")),
        "fade-to-center" => new XElement(P + "zoom", new XAttribute("dir", "in")),
        "fade-from-center" => new XElement(P + "zoom"),
        "move-from-left" => new XElement(P + "cover", new XAttribute("dir", "r")),
        "move-from-top" => new XElement(P + "cover", new XAttribute("dir", "d")),
        "move-from-right" => new XElement(P + "cover"),
        "move-from-bottom" => new XElement(P + "cover", new XAttribute("dir", "u")),
        "uncover-to-left" => new XElement(P + "pull"),
        "uncover-to-top" => new XElement(P + "pull", new XAttribute("dir", "u")),
        "uncover-to-right" => new XElement(P + "pull", new XAttribute("dir", "r")),
        "uncover-to-bottom" => new XElement(P + "pull", new XAttribute("dir", "d")),
        "roll-from-top" => new XElement(P + "push", new XAttribute("dir", "d")),
        "roll-from-left" => new XElement(P + "push", new XAttribute("dir", "r")),
        "roll-from-right" => new XElement(P + "push"),
        "roll-from-bottom" => new XElement(P + "push", new XAttribute("dir", "u")),
        "open-vertical" => new XElement(P + "split", new XAttribute("orient", "vert")),
        "open-horizontal" => new XElement(P + "split"),
        "close-vertical" => new XElement(P + "split", new XAttribute("orient", "vert"), new XAttribute("dir", "in")),
        "close-horizontal" => new XElement(P + "split", new XAttribute("dir", "in")),
        _ => new XElement(P + "fade"),
    };

    /// <summary>What moves on a page, by the nodes the page holds or by the effects files had before those.</summary>
    XElement? Timing(Sheet sheet)
    {
        var timeline = new OdfTimeline(document, parts, sheet.Part, sheet.Shapes, sheet.Paragraphs);
        if (sheet.Page.Element(OdfNs.Animation + "par") is { } root)
            return timeline.Make(root);
        return sheet.Page.Element(OdfNs.Presentation + "animations") is { } older && Earlier(older) is { } nodes ? timeline.Make(nodes) : null;
    }

    /// <summary>The effects of OpenDocument before it took SMIL's (presentation:animations), one after the other, as such nodes.</summary>
    static XElement? Earlier(XElement animations)
    {
        XNamespace anim = OdfNs.Animation, smil = OdfNs.Smil;
        var sequence = new XElement(anim + "seq", new XAttribute(OdfNs.Presentation + "node-type", "main-sequence"));
        foreach (var effect in animations.Descendants().Where(e => e.Name.Namespace == OdfNs.Presentation && e.Name.LocalName is "show-shape" or "show-text" or "hide-shape" or "hide-text"))
        {
            if (Said(effect, "shape-id") is not { } shape)
                continue;
            string? Of(string name) => (string?)effect.Attribute(OdfNs.Presentation + name);
            var hides = effect.Name.LocalName.StartsWith("hide", StringComparison.Ordinal);
            var (kind, from) = (Of("effect") ?? "none", Of("direction") ?? "from-left");
            var side = from.Contains("top", StringComparison.Ordinal) || from is "vertical" ? "Top" : from.Contains("bottom", StringComparison.Ordinal) ? "Bottom" : from.Contains("right", StringComparison.Ordinal) ? "Right" : "Left";
            var (type, subtype, back) = kind switch
            {
                "none" or "appear" or "hide" => ("", "", false),
                "move" or "move-short" or "laser" => ("slideWipe", "from" + side, false),
                "fade" => from is "to-center" or "from-center" ? ("irisWipe", "rectangle", from == "to-center") : ("barWipe", side is "Top" or "Bottom" ? "topToBottom" : "leftToRight", side is "Bottom" or "Right"),
                "stripes" => ("blindsWipe", from == "vertical" ? "vertical" : "horizontal", false),
                "open" => ("barnDoorWipe", from == "vertical" ? "vertical" : "horizontal", false),
                "close" => ("barnDoorWipe", from == "vertical" ? "vertical" : "horizontal", true),
                "dissolve" => ("dissolve", "", false),
                "lines" or "wavyline" => ("randomBarWipe", from == "vertical" ? "vertical" : "horizontal", false),
                "checkerboard" => ("checkerBoardWipe", from == "vertical" ? "down" : "across", false),
                _ => ("fade", "crossfade", false),
            };
            var seconds = Of("speed") switch { "slow" => "2s", "fast" => "0.5s", _ => "1s" };
            sequence.Add(new XElement(anim + "par", new XAttribute(smil + "begin", "next"), new XElement(anim + "par", new XAttribute(smil + "begin", "0s"),
                new XElement(anim + "par", new XAttribute(smil + "begin", OdfUnits.Seconds(Of("delay")) is { } wait and > 0 ? OdfUnits.Text(wait, 3) + "s" : "0s"), new XAttribute(smil + "fill", "hold"), new XAttribute(OdfNs.Presentation + "node-type", "on-click"), new XAttribute(OdfNs.Presentation + "preset-class", hides ? "exit" : "entrance"),
                    new XElement(anim + "set", new XAttribute(smil + "begin", hides && type.Length > 0 ? seconds : "0s"), new XAttribute(smil + "dur", "0.001s"), new XAttribute(smil + "fill", "hold"), new XAttribute(smil + "targetElement", shape), new XAttribute(smil + "attributeName", "visibility"), new XAttribute(smil + "to", hides ? "hidden" : "visible")),
                    type.Length == 0 ? null : new XElement(anim + "transitionFilter", new XAttribute(smil + "dur", seconds), new XAttribute(smil + "targetElement", shape), new XAttribute(smil + "type", type), new XAttribute(smil + "subtype", subtype), back ? new XAttribute(smil + "direction", "reverse") : null, hides ? new XAttribute(smil + "mode", "out") : null)))));
        }
        return sequence.HasElements ? new XElement(anim + "par", sequence) : null;
    }
}
