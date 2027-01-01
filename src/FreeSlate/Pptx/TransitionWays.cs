using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Pptx;

/// <summary>
/// The transitions by their names and as the file writes them, one table for both ways. Measured: PowerPoint 365 given each number of its object model (PpEntryEffect 257 to 3956) and saved; the attributes are
/// written where PowerPoint writes them.
/// </summary>
static class TransitionWays
{
    public static readonly XNamespace P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
    public static readonly XNamespace P15 = "http://schemas.microsoft.com/office/powerpoint/2012/main";
    public static readonly XNamespace P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main";

    public sealed record Way(SlideTransitionKind Kind, TransitionDirection? Direction, TransitionVariant Variant, int Spokes, XName Name, (string Name, string Value)[] Attributes);

    static readonly Way[] All = [.. Ways()];

    static (string, TransitionDirection)[] Sides => [("l", TransitionDirection.Left), ("u", TransitionDirection.Up), ("r", TransitionDirection.Right), ("d", TransitionDirection.Down)];
    static (string, TransitionDirection)[] Corners => [("lu", TransitionDirection.LeftUp), ("ru", TransitionDirection.RightUp), ("ld", TransitionDirection.LeftDown), ("rd", TransitionDirection.RightDown)];
    static (string, TransitionDirection)[] Lines => [("horz", TransitionDirection.Horizontal), ("vert", TransitionDirection.Vertical)];
    static (string, TransitionDirection)[] Outward => [("out", TransitionDirection.Out), ("in", TransitionDirection.In)];

    static IEnumerable<Way> Ways()
    {
        static Way One(SlideTransitionKind kind, XName name, TransitionVariant variant = TransitionVariant.Usual, TransitionDirection? direction = null, int spokes = 1, params (string, string)[] attributes) => new(kind, direction, variant, spokes, name, attributes);

        // A kind in all its directions; "said" are those of its attribute dir PowerPoint writes though the file would take them for granted.
        static IEnumerable<Way> Each(SlideTransitionKind kind, XName name, (string Value, TransitionDirection To)[] directions, bool said = false, TransitionVariant variant = TransitionVariant.Usual, params (string, string)[] more) =>
            directions.Select((d, i) => new Way(kind, d.To, variant, 1, name, [.. i > 0 || said ? [("dir", d.Value)] : Array.Empty<(string, string)>(), .. more]));

        static IEnumerable<Way> Both(SlideTransitionKind kind, string preset, TransitionDirection usual, TransitionVariant variant = TransitionVariant.Usual) =>
        [
            One(kind, P15 + "prstTrans", variant, usual, 1, ("prst", preset)),
            One(kind, P15 + "prstTrans", variant, usual == TransitionDirection.Left ? TransitionDirection.Right : TransitionDirection.Left, 1, ("prst", preset), ("invX", "1")),
        ];

        var p = Ns.P;
        return
        [
            One(SlideTransitionKind.Cut, p + "cut"),
            One(SlideTransitionKind.Cut, p + "cut", TransitionVariant.ThroughBlack, null, 1, ("thruBlk", "1")),
            One(SlideTransitionKind.Fade, p + "fade"),
            One(SlideTransitionKind.Fade, p + "fade", TransitionVariant.ThroughBlack, null, 1, ("thruBlk", "1")),
            .. Each(SlideTransitionKind.Push, p + "push", Sides),
            .. Each(SlideTransitionKind.Wipe, p + "wipe", Sides),
            // The corners of PowerPoint's wipe are a transition of their own in the file.
            .. Each(SlideTransitionKind.Wipe, p + "strips", Corners),
            One(SlideTransitionKind.Split, p + "split", direction: TransitionDirection.HorizontalOut),
            One(SlideTransitionKind.Split, p + "split", TransitionVariant.Usual, TransitionDirection.HorizontalIn, 1, ("dir", "in")),
            One(SlideTransitionKind.Split, p + "split", TransitionVariant.Usual, TransitionDirection.VerticalOut, 1, ("orient", "vert")),
            One(SlideTransitionKind.Split, p + "split", TransitionVariant.Usual, TransitionDirection.VerticalIn, 1, ("orient", "vert"), ("dir", "in")),
            .. Each(SlideTransitionKind.Reveal, P14 + "reveal", [Sides[0], Sides[2]]),
            One(SlideTransitionKind.Reveal, P14 + "reveal", TransitionVariant.ThroughBlack, TransitionDirection.Left, 1, ("thruBlk", "1")),
            One(SlideTransitionKind.Reveal, P14 + "reveal", TransitionVariant.ThroughBlack, TransitionDirection.Right, 1, ("thruBlk", "1"), ("dir", "r")),
            .. Each(SlideTransitionKind.RandomBars, p + "randomBar", Lines),
            One(SlideTransitionKind.Circle, p + "circle"),
            One(SlideTransitionKind.Diamond, p + "diamond"),
            One(SlideTransitionKind.Plus, p + "plus"),
            .. Each(SlideTransitionKind.Rectangle, p + "zoom", Outward),
            .. Each(SlideTransitionKind.Uncover, p + "pull", [.. Sides, .. Corners]),
            .. Each(SlideTransitionKind.Cover, p + "cover", [.. Sides, .. Corners]),
            One(SlideTransitionKind.Flash, P14 + "flash"),
            One(SlideTransitionKind.Morph, P159 + "morph", TransitionVariant.Usual, null, 1, ("option", "byObject")),
            One(SlideTransitionKind.Morph, P159 + "morph", TransitionVariant.ByWord, null, 1, ("option", "byWord")),
            One(SlideTransitionKind.Morph, P159 + "morph", TransitionVariant.ByCharacter, null, 1, ("option", "byChar")),
            .. Both(SlideTransitionKind.FallOver, "fallOver", TransitionDirection.Left),
            .. Both(SlideTransitionKind.Drape, "drape", TransitionDirection.Left),
            One(SlideTransitionKind.Curtains, P15 + "prstTrans", TransitionVariant.Usual, null, 1, ("prst", "curtains")),
            .. Both(SlideTransitionKind.Wind, "wind", TransitionDirection.Right),
            One(SlideTransitionKind.Prestige, P15 + "prstTrans", TransitionVariant.Usual, null, 1, ("prst", "prestige")),
            One(SlideTransitionKind.Fracture, P15 + "prstTrans", TransitionVariant.Usual, null, 1, ("prst", "fracture")),
            One(SlideTransitionKind.Crush, P15 + "prstTrans", TransitionVariant.Usual, null, 1, ("prst", "crush")),
            .. Both(SlideTransitionKind.PeelOff, "peelOff", TransitionDirection.Left),
            .. Both(SlideTransitionKind.PageCurl, "pageCurlSingle", TransitionDirection.Left),
            .. Both(SlideTransitionKind.PageCurl, "pageCurlDouble", TransitionDirection.Left, TransitionVariant.Double),
            .. Both(SlideTransitionKind.Airplane, "airplane", TransitionDirection.Right),
            .. Both(SlideTransitionKind.Origami, "origami", TransitionDirection.Right),
            One(SlideTransitionKind.Dissolve, p + "dissolve"),
            .. Each(SlideTransitionKind.Checkerboard, p + "checker", Lines),
            .. Each(SlideTransitionKind.Blinds, p + "blinds", Lines),
            .. new[] { 1, 2, 3, 4, 8 }.Select(n => new Way(SlideTransitionKind.Clock, TransitionDirection.Clockwise, TransitionVariant.Usual, n, p + "wheel", n == 4 ? [] : [("spokes", n.ToString(CultureInfo.InvariantCulture))])),
            One(SlideTransitionKind.Clock, P14 + "wheelReverse", TransitionVariant.Usual, TransitionDirection.Counterclockwise, 1, ("spokes", "1")),
            One(SlideTransitionKind.Wedge, p + "wedge"),
            .. Each(SlideTransitionKind.Ripple, P14 + "ripple", [("center", TransitionDirection.Center), .. Corners]),
            One(SlideTransitionKind.Honeycomb, P14 + "honeycomb"),
            .. Each(SlideTransitionKind.Glitter, P14 + "glitter", Sides),
            .. Each(SlideTransitionKind.Glitter, P14 + "glitter", Sides, false, TransitionVariant.Hexagons, ("pattern", "hexagon")),
            .. Each(SlideTransitionKind.Vortex, P14 + "vortex", Sides),
            .. Each(SlideTransitionKind.Shred, P14 + "shred", [Outward[1], Outward[0]]),
            .. Each(SlideTransitionKind.Shred, P14 + "shred", [Outward[1], Outward[0]], false, TransitionVariant.Rectangles, ("pattern", "rectangle")),
            .. Each(SlideTransitionKind.Switch, P14 + "switch", [Sides[0], Sides[2]], true),
            .. Each(SlideTransitionKind.Flip, P14 + "flip", [Sides[0], Sides[2]], true),
            .. Each(SlideTransitionKind.Gallery, P14 + "gallery", [Sides[0], Sides[2]], true),
            .. Each(SlideTransitionKind.Cube, P14 + "prism", Sides),
            .. Each(SlideTransitionKind.Rotate, P14 + "prism", Sides, false, TransitionVariant.Usual, ("isContent", "1")),
            .. Each(SlideTransitionKind.Box, P14 + "prism", Sides, false, TransitionVariant.Usual, ("isInverted", "1")),
            .. Each(SlideTransitionKind.Orbit, P14 + "prism", Sides, false, TransitionVariant.Usual, ("isContent", "1"), ("isInverted", "1")),
            .. Each(SlideTransitionKind.Doors, P14 + "doors", Lines),
            .. Each(SlideTransitionKind.Window, P14 + "window", Lines),
            .. Each(SlideTransitionKind.Comb, p + "comb", Lines),
            .. Each(SlideTransitionKind.Zoom, P14 + "warp", Outward),
            One(SlideTransitionKind.ZoomAndRotate, p + "newsflash"),
            One(SlideTransitionKind.Random, p + "random"),
            .. Each(SlideTransitionKind.Pan, P14 + "pan", Sides),
            .. Each(SlideTransitionKind.FerrisWheel, P14 + "ferris", [Sides[0], Sides[2]], true),
            .. Each(SlideTransitionKind.Conveyor, P14 + "conveyor", [Sides[0], Sides[2]], true),
            .. Each(SlideTransitionKind.FlyThrough, P14 + "flythrough", [Outward[1], Outward[0]]),
            .. Each(SlideTransitionKind.FlyThrough, P14 + "flythrough", [Outward[1], Outward[0]], false, TransitionVariant.Bounce, ("hasBounce", "1")),
        ];
    }

    /// <summary>What a transition of a name writes into the file; null where there is none like it.</summary>
    public static Way? Of(SlideTransition asked) => All.FirstOrDefault(w => w.Kind == asked.Kind && w.Variant == asked.Variant && (asked.Direction == null || w.Direction == asked.Direction) && (w.Kind != SlideTransitionKind.Clock || w.Spokes == asked.Spokes));

    /// <summary>The name of a transition of the file; null for one that has none here.</summary>
    public static Way? Of(XElement effect)
    {
        var said = Said(effect.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => (a.Name.LocalName, a.Value)));
        return All.FirstOrDefault(w => w.Name == effect.Name && Said(w.Attributes).SetEquals(said));

        HashSet<(string, string)> Said(IEnumerable<(string Name, string Value)> attributes) =>
            [.. attributes.Select(a => (a.Name, Value: a.Value switch { "true" => "1", "false" => "0", _ => a.Value })).Where(a => a.Value != Usual(effect.Name.LocalName, a.Name))];
    }

    /// <summary>What an attribute is where it is not said (ECMA-376 Part 1, 19.5, and [MS-PPTX]).</summary>
    static string? Usual(string effect, string attribute) => attribute switch
    {
        "dir" => effect switch
        {
            "blinds" or "checker" or "comb" or "randomBar" or "doors" or "window" => "horz",
            "strips" => "lu",
            "zoom" or "split" or "warp" => "out",
            "shred" or "flythrough" => "in",
            "ripple" => "center",
            _ => "l",
        },
        "orient" => "horz",
        "spokes" => "4",
        "pattern" => effect == "shred" ? "strip" : "diamond",
        "option" => "byObject",
        "thruBlk" or "hasBounce" or "isContent" or "isInverted" or "invX" or "invY" => "0",
        _ => null,
    };
}
