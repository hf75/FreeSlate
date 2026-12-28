using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Pptx;

namespace FreeSlate.Odf;

// Shapes that stand in or beside a text: they say so in the style of their outermost element, and a box of text that stands straight
// is a frame whose size holds its line.
sealed partial class OdfShapeWriter
{
    /// <summary>The text of a shape that is not the drawing's own but one of a document: marks the shape.</summary>
    /// <param name="Content">Its paragraphs, lists and tables, written.</param>
    public sealed record Told(List<XElement> Content);

    /// <summary>What the outermost element of a shape in a text says of where it stands, until that element is written; a group is asked with the box round all that is in it.</summary>
    Func<(double Left, double Top, double Right, double Bottom)?, IEnumerable<XAttribute>>? standing;

    /// <summary>A shape that stands in or beside a text, with the link round it that a click on it follows; null for one that shows nothing.</summary>
    /// <param name="stands">What its style says of where it stands: for a group by the box round all its shapes, which is all the room it has, in points.</param>
    public XElement? InText(XElement shape, Sheet page, Func<(double Left, double Top, double Right, double Bottom)?, IEnumerable<XAttribute>> stands)
    {
        standing = stands;
        var made = Shapes([shape], page);
        standing = null;
        return made.Count > 0 ? made[0] : null;
    }

    /// <summary>The box round what is drawn of elements, in points.</summary>
    static (double Left, double Top, double Right, double Bottom)? Around(IEnumerable<XElement> elements)
    {
        (double Left, double Top, double Right, double Bottom)? result = null;
        foreach (var e in elements)
        {
            if (e.Name.Namespace != OdfNs.Draw && e.Name.Namespace != OdfNs.Dr3d)
                continue;
            (double Left, double Top, double Right, double Bottom)? own = null;
            if (e.Name.LocalName is "g" or "a")
                own = Around(e.Elements());
            else if (OdfUnits.Points((string?)e.Attribute(OdfNs.Svg + "x1")) is { } x1 && OdfUnits.Points((string?)e.Attribute(OdfNs.Svg + "x2")) is { } x2
                && OdfUnits.Points((string?)e.Attribute(OdfNs.Svg + "y1")) is { } y1 && OdfUnits.Points((string?)e.Attribute(OdfNs.Svg + "y2")) is { } y2)
                own = (Math.Min(x1, x2), Math.Min(y1, y2), Math.Max(x1, x2), Math.Max(y1, y2));
            else if (e.Attribute(OdfNs.Svg + "width") != null || e.Attribute(OdfNs.Svg + "height") != null)
                own = OdfPlace.Of(e).Bounds;
            if (own is var (left, top, right, bottom))
                result = result is var (l, t, r, b) ? (Math.Min(l, left), Math.Min(t, top), Math.Max(r, right), Math.Max(b, bottom)) : own;
        }
        return result;
    }

    /// <summary>What a shape comes to on its page, in the box it is given there.</summary>
    public static ShapeLook? LookOf(XElement shape, Sheet page) => page.Renderer.Look(shape, page.Part, SlideRenderer.OnPage, page.Held);

    /// <summary>Shapes that are one: in a text the group says how it stands there, not what is in it.</summary>
    XElement? Together(XElement shape, Func<List<XElement>> members)
    {
        var stands = standing;
        standing = null;
        var children = members();
        return children.Count == 0 ? null : Named(new XElement(Draw("g"),
            stands != null ? new XAttribute(Draw("style-name"), output.Styles.Style("graphic", new XElement(OdfNs.Style + "graphic-properties", stands(Around(children))))) : null, children), shape, first: true);
    }

    /// <summary>The line of a frame in a text, which its size holds, and how wide it is; null for one no such line can be.</summary>
    public static (XAttribute[] Said, double Width)? Framing(Outline? line)
    {
        static XAttribute Border(string said) => new(OdfNs.Fo + "border", said);
        if (line is not { Visible: true })
            return ([Border("none")], 0);
        if (line.Fill is not SolidFill { Color: { A: > 0.995 } color })
            return null;
        var width = Math.Max(0.05, line.WidthEmu / OdfUnits.EmuPerPoint);
        var size = OdfUnits.PointText(width);
        string Shares(double inner, double gap, double outer) => string.Join(' ', new[] { inner, gap, outer }.Select(s => OdfUnits.PointText(s * width)));
        switch (line.Compound)
        {
            case "dbl":
                return ([Border($"{size} double {color.ToHex()}"), new XAttribute(OdfNs.Style + "border-line-width", Shares(1 / 3.0, 1 / 3.0, 1 / 3.0))], width);
            case "thickThin":
                return ([Border($"{size} double {color.ToHex()}"), new XAttribute(OdfNs.Style + "border-line-width", Shares(0.2, 0.2, 0.6))], width);
            case "thinThick":
                return ([Border($"{size} double {color.ToHex()}"), new XAttribute(OdfNs.Style + "border-line-width", Shares(0.6, 0.2, 0.2))], width);
            case "tri":
                return null;
        }
        var kind = line.CustomDash != null ? "dashed" : line.Dash switch
        {
            null or "solid" => "solid", "sysDot" or "dot" => "dotted", "dashDot" or "lgDashDot" or "sysDashDot" => "dash-dot", "lgDashDotDot" or "sysDashDotDot" => "dash-dot-dot", _ => "dashed",
        };
        return ([Border($"{size} {kind} {color.ToHex()}")], width);
    }

    /// <summary>The shadow a frame has in a text, by the one its shape throws; null for none.</summary>
    static XAttribute? Thrown(List<XAttribute> effects)
    {
        string? Said(string name) => effects.FirstOrDefault(a => a.Name == Draw(name))?.Value;
        return Said("shadow") == "visible" && Said("shadow-offset-x") is { } across && Said("shadow-offset-y") is { } down ? new XAttribute(OdfNs.Style + "shadow", $"{Said("shadow-color") ?? "#808080"} {across} {down}") : null;
    }

    static XAttribute[] Upright(string? direction) => direction switch
    {
        "vert" => [new(OdfNs.Style + "writing-mode", "tb-rl"), new(OdfNs.Loext + "writing-mode", "tb-rl90")],
        "vert270" => [new(OdfNs.Loext + "writing-mode", "bt-lr")],
        "eaVert" or "wordArtVert" or "wordArtVertRtl" => [new(OdfNs.Style + "writing-mode", "tb-rl")],
        "mongolianVert" => [new(OdfNs.Style + "writing-mode", "tb-lr")],
        _ => [],
    };

    /// <summary>What makes a frame one of the text for LibreOffice: without a style below its own it is a drawing there, and holds no tables.</summary>
    public static XAttribute Real => new(OdfNs.Style + "parent-style-name", "Frame");

    /// <summary>A box of text that stands straight in or beside a text, as a frame of it; null for a shape that is none.</summary>
    /// <param name="content">What stands in it.</param>
    /// <param name="stands">What its style says of its place, by how far the frame reaches beyond the shape: half its line.</param>
    /// <param name="next">The frame its text goes on in.</param>
    public XElement? Box(XElement shape, Sheet page, List<XElement> content, Func<double, IEnumerable<XAttribute>> stands, string? next) => Within(page, () =>
    {
        if (LookOf(shape, page) is not { Preset: "rect", Turn: 0, Mirrored: false, Scene: null, Solid: null } look || page.Renderer.TextOf(look, page.Held) is not { } words || Turned(shape, words, look) != null
            || Framing(look.Outline) is not var (line, thick))
            return null;
        var fit = words.Element("noAutofit", "normAutofit", "spAutoFit")?.Name.LocalName;
        var (grows, single) = (fit == "spAutoFit", words.Attribute("wrap") == "none");
        if (single && !grows)
            return null;
        // A box whose text runs down has the size it has: it would grow across.
        var upright = Upright(words.Attribute("vert"));
        if (upright.Length > 0)
            (grows, single) = (false, false);
        var (half, more, colors) = (thick / 2, Unseen(shape, look), page.Slide.Colors);
        var (x, y, width, height) = (look.Box.X / OdfUnits.EmuPerPoint, look.Box.Y / OdfUnits.EmuPerPoint, look.Box.W / OdfUnits.EmuPerPoint, look.Box.H / OdfUnits.EmuPerPoint);
        XAttribute Room(string side, string name, long otherwise) => new(OdfNs.Fo + ("padding-" + side), Length(Math.Max(0, words.Inset(name, otherwise) + more)));
        var effects = OdfPaintWriter.Effects(look.Effects, colors, 0, false).ToList();
        var count = int.TryParse(words.Attribute("numCol"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var said) ? said : 1;
        var properties = new XElement(OdfNs.Style + "graphic-properties", paint.Fill(look.Fill, width, height),
            look.Fill switch { SolidFill { Color: var color } when color.A > 0.995 => new XAttribute(OdfNs.Fo + "background-color", color.ToHex()), NoFill => new XAttribute(OdfNs.Fo + "background-color", "transparent"), _ => null },
            // The border is all the line a frame has: Word takes none for no border either.
            thick > 0 ? null : new XAttribute(Draw("stroke"), "none"), line, Room("left", "lIns", 91440), Room("right", "rIns", 91440), Room("top", "tIns", 45720), Room("bottom", "bIns", 45720), effects, Thrown(effects) ?? new XAttribute(OdfNs.Style + "shadow", "none"),
            new XAttribute(Draw("textarea-vertical-align"), words.Attribute("anchor") switch { "ctr" => "middle", "b" => "bottom", _ => "top" }), upright, Decorative(shape), stands(half),
            count > 1 ? new XElement(OdfNs.Style + "columns", new XAttribute(OdfNs.Fo + "column-count", count), new XAttribute(OdfNs.Fo + "column-gap", Length(words.Inset("spcCol", 0)))) : null);
        return Named(new XElement(Draw("frame"), new XAttribute(Draw("style-name"), output.Styles.Style("graphic", Real, properties)), single ? null : new XAttribute(Svg("width"), Length(width + thick)),
            grows ? null : new XAttribute(Svg("height"), Length(height + thick)), new XAttribute(Svg("x"), Length(x - half)), new XAttribute(Svg("y"), Length(y - half)),
            new XElement(Draw("text-box"), next != null ? new XAttribute(Draw("chain-next-name"), next) : null, single ? new XAttribute(OdfNs.Fo + "min-width", Length(width + thick)) : null,
                grows ? new XAttribute(OdfNs.Fo + "min-height", Length(height + thick)) : null, content)), shape, first: false);
    });

    /// <summary>A shape whose text holds more than a shape's may: the shape, and over it a frame with the text.</summary>
    XElement? Covered(XElement shape, ShapeLook look, TextRenderer.Looks words, List<XElement> content, XElement properties, XElement geometry) => Together(shape, () =>
    {
        const double Px = 9525;
        var (left, top, right, bottom) = (look.Drawn.TextLeft * Px, look.Drawn.TextTop * Px, look.Drawn.TextRight * Px, look.Drawn.TextBottom * Px);
        if (right - left < Px || bottom - top < Px)
            (left, top, right, bottom) = (0, 0, look.Box.W, look.Box.H);
        // The middle of the text turns about the middle of the shape.
        var (dx, dy) = ((left + right) / 2 - look.Box.W / 2, (top + bottom) / 2 - look.Box.H / 2);
        var (sin, cos) = Math.SinCos(look.Turn * Math.PI / 180);
        var (x, y) = (look.Box.X + look.Box.W / 2 + dx * cos - dy * sin, look.Box.Y + look.Box.H / 2 + dx * sin + dy * cos);
        var over = new XElement(OdfNs.Style + "graphic-properties", new XAttribute(Draw("fill"), "none"), new XAttribute(Draw("stroke"), "none"), Body(words, frame: true));
        return
        [
            new XElement(Draw("custom-shape"), new XAttribute(Draw("style-name"), output.Styles.Style("graphic", properties)), Place(look.Box, look.Turn), geometry),
            new XElement(Draw("frame"), new XAttribute(Draw("style-name"), output.Styles.Style("graphic", over, Direction(words))), Place((x - (right - left) / 2, y - (bottom - top) / 2, right - left, bottom - top), look.Turn),
                new XElement(Draw("text-box"), content)),
        ];
    });
}
