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
    /// <param name="Room">
    /// How far the room of its words stands off the shape's sides before either is turned, in points, as Word has it: that is not where the geometry has it in a shape that
    /// is turned over, or one that is turned while its words stand level (see Docx.Drawings.ShapeTextRect).
    /// </param>
    /// <param name="Aside">How much more its words keep from their left and right than from above and below, in points: a room that lies the other way round has that at its other sides.</param>
    /// <param name="Over">Whether the shape is turned over, which is written as half a turn and a mirror across.</param>
    /// <param name="Fit">How its lines find room, by our own layout.</param>
    public sealed record Told(List<XElement> Content, (double Left, double Top, double Right, double Bottom) Room, double Aside, bool Over, Lazy<Fitting> Fit);

    /// <summary>How the lines of a shape stand in Word and in LibreOffice, whose words are a drawing's there.</summary>
    /// <param name="More">How much higher the room has to be for the lines Word shows, in points: Word cuts a line where the room ends, LibreOffice shows none that does not fit.</param>
    /// <param name="Lower">How much lower the first line stands in LibreOffice, in points: with what its spacing adds above its letters, not below, and without the room above its paragraph.</param>
    /// <param name="Cut">Whether there are lines that find no room at all.</param>
    public readonly record struct Fitting(double More, double Lower, bool Cut);

    /// <summary>What the outermost element of a shape in a text says of where it stands, until that element is written; a group is asked with the box round all that is in it.</summary>
    Func<(double Left, double Top, double Right, double Bottom)?, IEnumerable<XAttribute>>? standing;

    /// <summary>Whether the picture that is written is one of the text itself, as the file of another program has it.</summary>
    bool owned;

    /// <summary>A shape that stands in or beside a text, with the link round it that a click on it follows; null for one that shows nothing.</summary>
    /// <param name="stands">What its style says of where it stands: for a group by the box round all its shapes, which is all the room it has, in points.</param>
    /// <param name="own">Whether it is a picture of the text itself and no drawn one.</param>
    public XElement? InText(XElement shape, Sheet page, Func<(double Left, double Top, double Right, double Bottom)?, IEnumerable<XAttribute>> stands, bool own)
    {
        (standing, owned) = (stands, own);
        var made = Shapes([shape], page);
        (standing, owned) = (null, false);
        return made.Count > 0 ? made[0] : null;
    }

    /// <summary>What LibreOffice shows of a text also where the words are a shape's own (measured): letters, blanks, breaks, links, lists without their signs, and what only marks a place.</summary>
    static readonly HashSet<string> Plain = new(StringComparer.Ordinal)
    {
        "p", "h", "span", "a", "s", "tab", "line-break", "soft-page-break", "list", "list-item", "list-header", "number", "meta", "conditional-text", "bookmark", "bookmark-start", "bookmark-end",
        "reference-mark", "reference-mark-start", "reference-mark-end", "toc-mark", "toc-mark-start", "toc-mark-end", "user-index-mark", "user-index-mark-start", "user-index-mark-end",
        "alphabetical-index-mark", "alphabetical-index-mark-start", "alphabetical-index-mark-end", "change", "change-start", "change-end",
    };

    /// <summary>Whether the words of a shape hold what LibreOffice shows only where they are a frame of the text: a table, a picture or a field.</summary>
    static bool Holds(XElement words) => words.DescendantsAndSelf().Any(e => e.Name.Namespace == OdfNs.Table || e.Name.Namespace == OdfNs.Draw || e.Name.Namespace == OdfNs.Text && !Plain.Contains(e.Name.LocalName));

    /// <summary>Has the words of a shape that are its own say themselves all they look like, and has their links stand where they are seen.</summary>
    void Alone(XElement words)
    {
        OdfTextWriter.Inward(words);
        foreach (var e in words.DescendantsAndSelf().Where(e => e.Name.Namespace == OdfNs.Text && e.Name.LocalName is "p" or "h" or "span"))
        {
            if (e.Attribute(OdfNs.Text + "style-name") is { } style)
                style.Value = output.Whole(e.Name.LocalName == "span" ? "text" : "paragraph", style.Value);
        }
    }

    /// <summary>
    /// Whether LibreOffice would show the words of the shape that is written next beside it were they a frame of the text (measured): those in a group that begins
    /// below the top of its room in the line stand higher than their shapes by as much, and those of a shape that keeps to the left or right of its room begin
    /// or end where the shape does, not where its text does. Words that are the shape's own stay where they are, but hold nothing but text.
    /// </summary>
    public bool Adrift { get; set; }

    /// <summary>How far down the uppermost of a group's shapes begins, in points.</summary>
    public static double Top(XElement group, Sheet page)
    {
        IEnumerable<double> Tops(XElement shape, SlideRenderer.Placement placement) => shape.Name.LocalName == "grpSp"
            ? SlideRenderer.Members(shape).SelectMany(m => Tops(m, page.Renderer.Inside(shape, page.Part, placement)))
            : page.Renderer.Look(shape, page.Part, placement, page.Held) is { Box: var (x, y, w, h), Turn: var turn }
                ? [new OdfPlace(x / OdfUnits.EmuPerPoint, y / OdfUnits.EmuPerPoint, w / OdfUnits.EmuPerPoint, h / OdfUnits.EmuPerPoint, turn).Bounds.Top] : [];
        return Tops(group, SlideRenderer.OnPage).DefaultIfEmpty(0).Min();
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

    /// <summary>How far the shadow of something drawn reaches for other programs, by what is written of it; null for none.</summary>
    public static (double Left, double Top, double Right, double Bottom)? Reach(ShapeLook look, Sheet page)
    {
        var said = OdfPaintWriter.Effects(look.Effects, page.Slide.Colors, look.Turn, look.Mirrored).ToList();
        return OdfPaint.Reach(n => said.FirstOrDefault(a => a.Name == n)?.Value);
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

    /// <summary>The shadow a frame has in a text, by the one its shape throws, and what it takes of the frame at each side; null for none.</summary>
    static XAttribute? Thrown(List<XAttribute> effects, out (double Left, double Top, double Right, double Bottom) room)
    {
        room = default;
        string? Said(string name) => effects.FirstOrDefault(a => a.Name == Draw(name))?.Value;
        if (Said("shadow") != "visible" || Said("shadow-offset-x") is not { } across || Said("shadow-offset-y") is not { } down)
            return null;
        // It lies within the size of a frame there, as wide as the mean of both its distances (see OdfWords.Shade).
        var (x, y) = (OdfUnits.Points(across) ?? 0, OdfUnits.Points(down) ?? 0);
        var far = (Math.Abs(x) + Math.Abs(y)) / 2;
        room = (x < 0 ? far : 0, y < 0 ? far : 0, x < 0 ? 0 : far, y < 0 ? 0 : far);
        return new XAttribute(OdfNs.Style + "shadow", $"{Said("shadow-color") ?? "#808080"} {across} {down}");
    }

    /// <summary>What stands in a frame's style of its place, without what the frame itself takes for its shadow: the text beside it no longer has to keep that from it.</summary>
    /// <param name="spared">What was taken of the margins, for the frame to say (see <see cref="OdfWords"/>); null for a frame without a shadow.</param>
    static List<XAttribute> Less(IEnumerable<XAttribute> stands, (double Left, double Top, double Right, double Bottom) shade, out XAttribute? spared)
    {
        spared = null;
        var said = stands.ToList();
        if (shade == default)
            return said;
        var taken = new double[4];
        var (sides, wanted) = (new[] { "left", "top", "right", "bottom" }, new[] { shade.Left, shade.Top, shade.Right, shade.Bottom });
        for (var i = 0; i < said.Count; i++)
        {
            var side = said[i].Name.Namespace == OdfNs.Fo && said[i].Name.LocalName.StartsWith("margin-", StringComparison.Ordinal) ? Array.IndexOf(sides, said[i].Name.LocalName[7..]) : -1;
            if (side < 0)
                continue;
            var room = OdfUnits.Points(said[i].Value) ?? 0;
            taken[side] = Math.Clamp(wanted[side], 0, Math.Max(0, room));
            said[i] = new XAttribute(said[i].Name, Length(room - taken[side]));
        }
        spared = Spared(taken[0], taken[1], taken[2], taken[3]);
        return said;
    }

    /// <summary>What a frame or shape says of the room round it that is not said among its margins, as its shadow takes it for other programs.</summary>
    public static XAttribute Spared(double left, double top, double right, double bottom) => new(Docx.Wml.W + "shadow", string.Join(' ', ((double[])[left, top, right, bottom]).Select(OdfUnits.PointText)));

    /// <summary>
    /// The way the lines of a shape run, in its own properties. Only one word says it there: of two for the same thing LibreOffice takes either, as it happens, in a style
    /// that says some thirty things (measured).
    /// </summary>
    static XAttribute[] Upright(string? direction) => direction switch
    {
        "vert" => [new(OdfNs.Loext + "writing-mode", "tb-rl90")],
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
        var (half, more, colors) = (thick / 2, Kept(shape, look, apart: false), page.Slide.Colors);
        var (x, y, width, height) = (look.Box.X / OdfUnits.EmuPerPoint, look.Box.Y / OdfUnits.EmuPerPoint, look.Box.W / OdfUnits.EmuPerPoint, look.Box.H / OdfUnits.EmuPerPoint);
        var sides = Sides(words.Attribute("vert"), apart: true);
        XAttribute Room(string side, string name) => new(OdfNs.Fo + ("padding-" + side), Length(Math.Max(0, Inset(words, name) + more)));
        var effects = OdfPaintWriter.Effects(look.Effects, colors, 0, false).ToList();
        var shadow = Thrown(effects, out var shade);
        var count = int.TryParse(words.Attribute("numCol"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var said) ? said : 1;
        var properties = new XElement(OdfNs.Style + "graphic-properties", paint.Fill(look.Fill, width, height),
            look.Fill switch { SolidFill { Color: var color } when color.A > 0.995 => new XAttribute(OdfNs.Fo + "background-color", color.ToHex()), NoFill => new XAttribute(OdfNs.Fo + "background-color", "transparent"), _ => null },
            // The border is all the line a frame has: Word takes none for no border either.
            thick > 0 ? null : new XAttribute(Draw("stroke"), "none"), line, Room("left", sides.Left), Room("right", sides.Right), Room("top", sides.Top), Room("bottom", sides.Bottom), effects, shadow ?? new XAttribute(OdfNs.Style + "shadow", "none"),
            new XAttribute(Draw("textarea-vertical-align"), words.Attribute("anchor") switch { "ctr" => "middle", "b" => "bottom", _ => "top" }), Rest(words), upright, Decorative(shape), Less(stands(half), shade, out var spared),
            count > 1 ? new XElement(OdfNs.Style + "columns", new XAttribute(OdfNs.Fo + "column-count", count), new XAttribute(OdfNs.Fo + "column-gap", Length(words.Inset("spcCol", 0)))) : null);
        var (wide, high) = (Length(width + thick + shade.Left + shade.Right), Length(height + thick + shade.Top + shade.Bottom));
        return Named(new XElement(Draw("frame"), new XAttribute(Draw("style-name"), output.Styles.Style("graphic", Real, properties)), single ? null : new XAttribute(Svg("width"), wide),
            grows ? null : new XAttribute(Svg("height"), high), new XAttribute(Svg("x"), Length(x - half - shade.Left)), new XAttribute(Svg("y"), Length(y - half - shade.Top)), spared,
            new XElement(Draw("text-box"), next != null ? new XAttribute(Draw("chain-next-name"), next) : null, single ? new XAttribute(OdfNs.Fo + "min-width", wide) : null,
                // Word's box shrinks to its text as well: others know a least height only, so that is said besides.
                grows ? new XAttribute(OdfNs.Fo + "min-height", high) : null, grows ? new XAttribute(Docx.Wml.W + "hRule", "auto") : null, content)), shape, first: false);
    });

    /// <summary>What of the room at the bottom of a shape is the one below its last paragraph, as the paragraph's own words say it too.</summary>
    static XAttribute? Rest(TextRenderer.Looks words) => words.Attribute(Docx.Wml.Own + "after") is { } rest ? new XAttribute(Docx.Wml.W + "after", rest) : null;

    /// <summary>Gives the tables in a shape the names LibreOffice has for them: the standard has none there.</summary>
    static void Extended(List<XElement> content)
    {
        foreach (var element in content.SelectMany(e => e.DescendantsAndSelf()).Where(e => e.Name.Namespace == OdfNs.Table).ToList())
            element.Name = OdfNs.Loext + element.Name.LocalName;
    }
}
