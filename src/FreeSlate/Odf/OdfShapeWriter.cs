using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Pptx;

namespace FreeSlate.Odf;

/// <summary>
/// The shapes of a page as OpenDocument draws them, from what the engine works out of them: frames with text, pictures, drawn shapes,
/// lines, connectors and groups. Every property is said, for programs differ in what they take for granted.
/// </summary>
sealed partial class OdfShapeWriter
{
    readonly OdfOutput output;
    readonly OdfPaintWriter paint;
    readonly OdfTextWriter text;
    readonly PresentationContext context;

    /// <summary>The page whose shapes are written now.</summary>
    Sheet sheet = null!;

    /// <summary>Whether lines are as high as the size of their letters says, whatever their font: so PowerPoint has them.</summary>
    public bool? Even { get; init; }

    public OdfShapeWriter(OdfOutput output, PresentationContext context)
    {
        (this.output, this.context, paint) = (output, context, new OdfPaintWriter(output));
        text = new OdfTextWriter(output) { Address = link => Address(link), Equation = Equation, Picture = label => label.Element(Ns.A + "blip") is { } blip ? Bytes(blip) : null };
    }

    /// <summary>A page while its shapes are written.</summary>
    /// <param name="Part">The part the shapes stand in, whose relationships they name.</param>
    /// <param name="Held">Whether placeholders say what their layout and master say of them.</param>
    /// <param name="Prefix">What stands before the shapes' numbers in their names for other elements; null for shapes nobody calls.</param>
    public sealed record Sheet(SlideRenderer Renderer, SlideContext Slide, string Part, bool Held, string? Prefix)
    {
        /// <summary>Whether its placeholders are called by their classes: those of drawings are frames like others.</summary>
        public bool Classes { get; init; }

        /// <summary>Whether it is a page others stand on: its placeholders show how theirs look.</summary>
        public bool Pattern { get; init; }

        /// <summary>The master page whose styles stand below its titles and texts; null where there are none.</summary>
        public string? Family { get; init; }

        /// <summary>The number of the slide a page of notes shows a picture of; 0 for its master.</summary>
        public int Shows { get; init; }

        /// <summary>The numbers of the shapes whose paragraphs have names of their own, for effects on them.</summary>
        public HashSet<string> Spoken { get; init; } = [];

        /// <summary>The shapes by their numbers, for the connectors that hold on to them.</summary>
        public Dictionary<string, ShapeLook> Known { get; } = new(StringComparer.Ordinal);

        /// <summary>Where a link on a shape of a text leads: there it stands round the shape; null for pages, where a click does what it says.</summary>
        public Func<XElement, string?>? Leads { get; init; }

        /// <summary>The addresses of the cells a reference of a chart names; null for pages that lie in no workbook.</summary>
        public Func<string, string?>? Cells { get; init; }

        /// <summary>The name of a shape for others, by its number.</summary>
        public string? Name(string? id) => Prefix != null && id != null ? Prefix + id : null;
    }

    /// <summary>The text of the shapes.</summary>
    public OdfTextWriter Text => text;

    /// <summary>What a slide is called by those that lead to it, by its number.</summary>
    public Func<int, string?> SlideName { get; init; } = _ => null;

    static XName Draw(string name) => OdfNs.Draw + name;
    static XName Svg(string name) => OdfNs.Svg + name;

    /// <summary>A length in points that keeps Office's own units.</summary>
    static string Length(double points) => OdfUnits.Text(points, 4) + "pt";

    /// <summary>The shapes of a page, in the order they lie one over the other.</summary>
    public List<XElement> Shapes(IEnumerable<XElement> shapes, Sheet page)
    {
        var before = sheet;
        sheet = page;
        var list = shapes.ToList();
        foreach (var shape in list)
            Know(shape, SlideRenderer.OnPage);
        var result = Shapes(list, SlideRenderer.OnPage);
        sheet = before;
        return result;
    }

    /// <summary>Has a page know shapes that are written one by one, so that its connectors can hold on to them.</summary>
    public void Know(IEnumerable<XElement> shapes, Sheet page)
    {
        var before = sheet;
        sheet = page;
        foreach (var shape in shapes)
            Know(shape, SlideRenderer.OnPage);
        sheet = before;
    }

    List<XElement> Shapes(IEnumerable<XElement> shapes, SlideRenderer.Placement placement) => [.. shapes.SelectMany(s => Shape(s, placement))];

    /// <summary>Remembers where the shapes stand that connectors could hold on to.</summary>
    void Know(XElement shape, SlideRenderer.Placement placement)
    {
        if (shape.Name.LocalName == "grpSp")
        {
            var inside = sheet.Renderer.Inside(shape, sheet.Part, placement);
            foreach (var child in SlideRenderer.Members(shape))
                Know(child, inside);
        }
        else if (SlideRenderer.Identity(shape).Str("id") is { } id && shape.Name.LocalName is "sp" or "pic" && sheet.Renderer.Look(shape, sheet.Part, placement, sheet.Held) is { } look)
            sheet.Known.TryAdd(id, look);
    }

    IEnumerable<XElement> Shape(XElement shape, SlideRenderer.Placement placement)
    {
        var made = Made(shape, placement).Select(e => output.Told(e, shape));
        return sheet.Leads is { } leads && SlideRenderer.Identity(shape)?.Element(Ns.A + "hlinkClick") is { } link && leads(link) is { } to
            ? made.Select(e => new XElement(Draw("a"), new XAttribute(OdfNs.XLink + "type", "simple"), new XAttribute(OdfNs.XLink + "href", to), e)) : made;
    }

    IEnumerable<XElement> Made(XElement shape, SlideRenderer.Placement placement)
    {
        switch (shape.Name.LocalName)
        {
            case "grpSp":
                return Together(shape, () => Shapes(SlideRenderer.Members(shape), sheet.Renderer.Inside(shape, sheet.Part, placement))) is { } group ? [group] : [];
            case "pic":
                return Picture(shape, placement) is { } picture ? [picture] : [];
            case "sp" or "cxnSp":
                return sheet.Renderer.Look(shape, sheet.Part, placement, sheet.Held) is { } look && Drawn(shape, look) is { } drawn ? [drawn] : [];
            case "graphicFrame":
                return Framed(shape, placement);
            case "contentPart":
                return Shown(shape, placement);
            default:
                return [];
        }
    }

    /// <summary>Gives an element its shape's name, number and description, says that it is not to be seen, and what a click on it does.</summary>
    /// <param name="first">Whether they stand before the element's content; in a frame they stand behind it.</param>
    /// <param name="areas">The parts of a picture that lead somewhere.</param>
    XElement Named(XElement made, XElement shape, bool first, XElement? areas = null)
    {
        var said = SlideRenderer.Identity(shape);
        var attributes = new List<XAttribute>();
        if (sheet.Name(said.Str("id")) is { } id)
            attributes.AddRange([new XAttribute(OdfNs.Xml + "id", id), new XAttribute(Draw("id"), id)]);
        if (said.Str("name") is { Length: > 0 } name)
            attributes.Add(new XAttribute(Draw("name"), name));
        // Groups have no layer in the standard.
        if (SlideRenderer.Unseen(shape))
            attributes.AddRange(made.Name == Draw("g") ? [new XAttribute(OdfNs.DrawOoo + "display", "none")] : [new XAttribute(OdfNs.DrawOoo + "display", "none"), new XAttribute(Draw("layer"), "Invisible")]);
        made.ReplaceAttributes(attributes, made.Attributes());
        XElement?[] words =
        [
            said.Str("title") is { Length: > 0 } title ? new XElement(Svg("title"), title) : null, said.Str("descr") is { Length: > 0 } description ? new XElement(Svg("desc"), description) : null,
        ];
        var clicks = sheet.Leads == null ? Clicks(said?.Element(Ns.A + "hlinkClick")) : null;
        if (first)
            made.AddFirst(words, clicks);
        else
            made.Add(clicks, areas, words);
        return made;
    }

    /// <summary>Where a shape stands: its box, and the matrix that turns it.</summary>
    public static IEnumerable<XAttribute> Place((double X, double Y, double W, double H) box, double turn)
    {
        const double Emu = OdfUnits.EmuPerPoint;
        var (x, y, w, h) = (box.X / Emu, box.Y / Emu, box.W / Emu, box.H / Emu);
        yield return new XAttribute(Svg("width"), Length(w));
        yield return new XAttribute(Svg("height"), Length(h));
        if (turn == 0)
        {
            yield return new XAttribute(Svg("x"), Length(x));
            yield return new XAttribute(Svg("y"), Length(y));
            yield break;
        }
        // The corner turns about the middle.
        var (sin, cos) = Math.SinCos(turn * Math.PI / 180);
        var (left, top) = (x + w / 2 - (w / 2 * cos - h / 2 * sin), y + h / 2 - (w / 2 * sin + h / 2 * cos));
        yield return new XAttribute(Draw("transform"), $"rotate({OdfUnits.Text(-turn * Math.PI / 180, 8)}) translate({Length(left)} {Length(top)})");
    }

    /// <summary>The class of a placeholder; null for one that is none here.</summary>
    public static string? Class(XElement shape) => Placeholders.Ph(shape) is not { } ph ? null : Placeholders.Type(ph) switch
    {
        "title" or "ctrTitle" => "title",
        "subTitle" => "subtitle",
        "body" => shape.AncestorsAndSelf().Last().Name.LocalName is "notes" or "notesMaster" ? "notes" : "outline",
        "obj" => "object",
        "dt" => "date-time",
        "ftr" => "footer",
        "hdr" => "header",
        "sldNum" => "page-number",
        "chart" => "chart",
        "tbl" => "table",
        "dgm" => "orgchart",
        "pic" or "clipArt" => "graphic",
        "sldImg" => "page",
        _ => "object",
    };

    /// <summary>The attributes that name a shape's style and, for a placeholder, its class.</summary>
    IEnumerable<XAttribute> Styled(XElement shape, bool empty, params XObject?[] properties)
    {
        if (!sheet.Classes || Class(shape) is not { } kind)
        {
            if (standing is { } stands)
            {
                properties.OfType<XElement>().First(p => p.Name == OdfNs.Style + "graphic-properties").Add(stands(null));
                standing = null;
            }
            return [new XAttribute(Draw("style-name"), output.Styles.Style("graphic", properties))];
        }
        // A text on a slide is one of the outline whatever the place could have held.
        if (!sheet.Pattern && kind == "object" && shape.Name.LocalName == "sp")
            kind = "outline";
        return
        [
            new XAttribute(OdfNs.Presentation + "style-name", output.Styles.Style("presentation", [Below(kind), .. properties])), new XAttribute(OdfNs.Presentation + "class", kind),
            new XAttribute(OdfNs.Presentation + "placeholder", empty ? "true" : "false"), new XAttribute(OdfNs.Presentation + "user-transformed", "true"),
        ];
    }

    /// <summary>The master page's style for what a placeholder holds, by which other programs know how new text in it looks.</summary>
    XAttribute? Below(string kind) => sheet.Family is { } family && family + kind switch
    {
        "title" => "-title", "subtitle" => "-subtitle", "outline" or "object" => "-outline1", "notes" => "-notes", _ => "-backgroundobjects",
    } is var name && output.Known.Contains(name) ? new XAttribute(OdfNs.Style + "parent-style-name", name) : null;

    static readonly HashSet<string> Lines = new(StringComparer.Ordinal) { "line", "straightConnector1" };

    /// <summary>A shape that is drawn: a frame of text, a line, a connector, or any outline.</summary>
    XElement? Drawn(XElement shape, ShapeLook look)
    {
        if (Placeholders.Ph(shape) is { } ph)
        {
            if (sheet.Classes && Placeholders.Type(ph) == "sldImg")
            {
                return Named(new XElement(Draw("page-thumbnail"), Styled(shape, empty: false, new XElement(OdfNs.Style + "graphic-properties", new XAttribute(Draw("fill"), "none"), paint.Line(look.Outline, ends: false))),
                    Place(look.Box, look.Turn), sheet.Shows > 0 ? new XAttribute(Draw("page-number"), sheet.Shows) : null), shape, first: false);
            }
            // A drawing has no prompts: what stands on the page all others stand on is seen on all of them.
            if (!sheet.Classes && (sheet.Pattern || SlideRenderer.Empty(shape)))
                return null;
        }
        var (width, height) = (look.Box.W / OdfUnits.EmuPerPoint, look.Box.H / OdfUnits.EmuPerPoint);
        var line = look.Preset != null && Lines.Contains(look.Preset);
        var words = sheet.Renderer.TextOf(look, sheet.Held);
        var told = shape.Annotation<Told>()?.Content;
        var speaks = told != null ? told.Any(e => e.HasElements || e.Value.Length > 0) : words != null && words.Holder.Descendants().Any(e => e.Name == Ns.A + "t" && e.Value.Length > 0 || e.Name == Ns.A + "fld" || e.Name == Equations.Equation.A14 + "m");
        if (line && !speaks || shape.Name.LocalName == "cxnSp" && look.Preset != null && (look.Preset.StartsWith("bentConnector", StringComparison.Ordinal) || look.Preset.StartsWith("curvedConnector", StringComparison.Ordinal)))
        {
            if (Connector(shape, look) is { } connector)
                return Named(connector, shape, first: true);
        }
        var colors = sheet.Slide.Colors;
        if (words?.Element("prstTxWarp") is { } warp && TextWarp.Definition(warp) != null && speaks)
            return Warped(shape, look, words, warp);

        var ends = look.Drawn.Paths.Any(p => p.Segments.Count > 0 && p.Segments[^1].Command != 'Z');
        var plain = look.Preset == "rect" && !look.Mirrored && look.Drawn.Paths.Count == 1 && look.Scene == null && look.Solid == null;
        var held = sheet.Classes && Class(shape) != null;
        var single = words?.Attribute("wrap") == "none";
        var grows = words?.Element("noAutofit", "normAutofit", "spAutoFit")?.Name.LocalName == "spAutoFit";
        // A frame whose lines do not break takes their width everywhere but in Office: only one that has it anyhow is a frame.
        // Nor has a frame lines that run up, or down with the letters turned that would stand upright there.
        var turned = words?.Attribute("vert") is "vert270" || words?.Attribute("vert") == "vert" && words.Holder.Value.EnumerateRunes().Any(r => FreeSlate.Text.Scripts.Upright(r.Value));
        var frame = plain && words != null && (held || shape.Element(Ns.P + "nvSpPr")?.Element(Ns.P + "cNvSpPr").Bool("txBox") == true && !(single && !grows) && !turned) && Turned(shape, words, look) is null;
        var direction = words != null ? Direction(words, frame) : null;
        var (box, turn) = words != null && !frame ? Turned(shape, words, look) ?? (null, 0) : (null, 0);
        // The words of a shape in a text are a frame of that text to LibreOffice, where the style says so: tables, pictures, fields, the signs of lists and what the
        // common styles say are seen in no other. They stand upright there whatever becomes of the shape.
        var apart = told != null && speaks && (told.Exists(Holds) || Math.Abs(Math.IEEERemainder(look.Turn + turn, 360)) < 0.01 && (!Adrift || told.Exists(e => e.DescendantsAndSelf(OdfNs.Text + "list").Any())));
        var spoken = shape.Annotation<Told>();
        var fit = spoken != null && !apart ? spoken.Fit.Value : default;
        if (apart || fit.More > 0 || Math.Abs(fit.Lower) > 0.05)
            box = Placed(spoken!, words!, look, framed: apart, fit)?.Box;
        if (!apart)
            told?.ForEach(Alone);
        var properties = new XElement(OdfNs.Style + "graphic-properties", paint.Fill(line ? Fill.None : look.Fill, look), paint.Line(look.Outline, ends || line),
            OdfPaintWriter.Effects(look.Effects, colors, look.Turn, look.Mirrored), words != null ? Body(words, frame, Kept(shape, look, apart), Spare(shape), apart, fit.Cut) : null, words != null ? Upright(words.Attribute("vert")) : null, Decorative(shape));
        if (shape.Annotation<Overfull>() != null)
            properties.SetAttributeValue(OdfNs.Style + "shrink-to-fit", "false");
        if (frame && !apart)
        {
            var said = Styled(shape, empty: !speaks && !sheet.Pattern && held, properties, direction);
            return Named(new XElement(Draw("frame"), said, Place(look.Box, look.Turn), Scale(words!, shape), new XElement(Draw("text-box"), told ?? Words(shape, words!))), shape, first: false);
        }
        properties.Add(OdfSolidWriter.Sides(look.Solid, colors));
        var geometry = OdfGeometryWriter.Write(look, box, turn, words != null && IsUpright(words) ? true : spoken != null && box != null ? false : null, spoken?.Over == true);
        OdfSolidWriter.Deepen(geometry, look.Scene, look.Solid, colors);
        if (apart)
            Extended(told!);
        return Named(new XElement(Draw("custom-shape"), Styled(shape, empty: false, apart ? Real : null, properties, direction), Place(look.Box, look.Turn), words != null ? Scale(words, shape) : null,
            words != null ? told ?? Words(shape, words) : null, geometry), shape, first: true);
    }

    /// <summary>What a paragraph of a shape is called by the effects on it.</summary>
    public static string Paragraph(string shape, int place) => shape + "_" + place.ToString(CultureInfo.InvariantCulture);

    /// <summary>The paragraphs of a shape, those that move by themselves with their names.</summary>
    List<XElement> Words(XElement shape, TextRenderer.Looks words)
    {
        var result = text.Paragraphs(words);
        if (SlideRenderer.Identity(shape).Str("id") is { } id && sheet.Spoken.Contains(id) && sheet.Name(id) is { } name)
        {
            var place = 0;
            foreach (var paragraph in result.SelectMany(e => e.DescendantsAndSelf(OdfNs.Text + "p")))
            {
                var called = Paragraph(name, place++);
                paragraph.Add(new XAttribute(OdfNs.Xml + "id", called), new XAttribute(OdfNs.Text + "id", called));
            }
        }
        return result;
    }

    /// <summary>Whether a shape's text does not turn with it.</summary>
    static bool IsUpright(TextRenderer.Looks words) => words.Attribute("upright") is "1" or "true";

    /// <summary>
    /// Where a text stands that has a place or a turn of its own: its box in thousandths of a point of the shape, and how far it is turned in it as it is seen, clockwise;
    /// null for one that has neither.
    /// </summary>
    static ((double, double, double, double)? Box, double Turn)? Turned(XElement shape, TextRenderer.Looks words, ShapeLook look)
    {
        // In a shape that is mirrored a text turns the other way round, as the slide renderer has it, unless it stands upright: that takes the turn of the shape back,
        // and where the shape lies on its side its room lies the other way round in it (see SlideRenderer).
        var upright = IsUpright(words);
        if (shape.Annotation<Told>() is { } told)
            return Placed(told, words, look, framed: upright);
        var sense = look.Mirrored && !upright ? -1 : 1;
        var turn = (long.TryParse(words.Attribute("rot"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var rot) ? rot / 60000.0 : 0) * sense - (upright ? look.Turn : 0);
        if (upright && OdfGeometryWriter.Standing(look) is { } room)
            return (room, turn);
        if (shape.Element(Ns.P + "txXfrm") is not { } own || own.Element(Ns.A + "ext") is not { } size || own.Element(Ns.A + "off") is not { } at || shape.Element(Ns.P + "spPr")?.Element(Ns.A + "xfrm") is not { } place
            || place.Element(Ns.A + "off") is not { } corner || place.Element(Ns.A + "ext") is not { } extent)
            return turn != 0 ? (null, turn) : null;
        // The words of a diagram's shape have a box beside the shape's, in the same coordinates.
        var scale = extent.Long("cx") is > 0 and var whole ? look.Box.W / whole : 1;
        var (w, h) = ((size.Long("cx") ?? 0) * scale, (size.Long("cy") ?? 0) * scale);
        var (dx, dy) = (((at.Long("x") ?? 0) + (size.Long("cx") ?? 0) / 2.0 - (corner.Long("x") ?? 0) - (extent.Long("cx") ?? 0) / 2.0) * scale,
            ((at.Long("y") ?? 0) + (size.Long("cy") ?? 0) / 2.0 - (corner.Long("y") ?? 0) - (extent.Long("cy") ?? 0) / 2.0) * scale);
        var (sin, cos) = Math.SinCos(-(place.Long("rot") ?? 0) / 60000.0 * Math.PI / 180);
        var (x, y) = (look.Box.W / 2 + dx * cos - dy * sin, look.Box.H / 2 + dx * sin + dy * cos);
        return (((x - w / 2) / 12.7, (y - h / 2) / 12.7, (x + w / 2) / 12.7, (y + h / 2) / 12.7), turn + (own.Long("rot") ?? 0) / 60000.0 * sense);
    }

    /// <summary>
    /// The same for the words of a text's shape, which Word turns with it or leaves level, and whose room it has where they were before that. LibreOffice turns the room
    /// with the shape and the words back about the middle of their room, keeping the distances from its sides as the words have them; words that are a frame of the text
    /// stand level always, as far from the upper left corner of the box round the turned shape as they would from that of the shape itself (measured with both).
    /// </summary>
    /// <param name="framed">Whether the words are a frame of the text.</param>
    /// <param name="fit">How their lines find room.</param>
    static ((double, double, double, double)? Box, double Turn)? Placed(Told told, TextRenderer.Looks words, ShapeLook look, bool framed = false, Fitting fit = default)
    {
        var (upright, w, h) = (IsUpright(words), look.Box.W / 12.7, look.Box.H / 12.7);
        var room = (Left: told.Room.Left * 1000, Top: told.Room.Top * 1000, Right: told.Room.Right * 1000, Bottom: told.Room.Bottom * 1000);
        // How far its middle stands off that of the shape, and half its size.
        var (dx, dy, across, down) = ((room.Left - room.Right) / 2, (room.Top - room.Bottom) / 2, (w - room.Left - room.Right) / 2, (h - room.Top - room.Bottom) / 2);
        if (upright && (look.Turn % 180 + 180) % 180 is >= 45 and < 135)
            (across, down) = (down + told.Aside * 500, across - told.Aside * 500);
        // The next line stands below the one before, or beside it where they run down or up.
        var (next, below) = words.Attribute("vert") switch { "vert" or "eaVert" or "wordArtVert" or "wordArtVertRtl" => (-1, 0), "vert270" or "mongolianVert" => (1, 0), _ => (0, 1) };
        (dx, dy) = (dx + next * (fit.More * 500 - fit.Lower * 1000), dy + below * (fit.More * 500 - fit.Lower * 1000));
        (across, down) = (across + Math.Abs(next) * fit.More * 500, down + below * fit.More * 500);
        if (framed)
        {
            // Such words keep no negative distance from the sides of their room: it is made as much larger.
            double Beyond(string name) => Math.Max(0, -Padding(words, name, 0)) * 500;
            (dx, dy) = (dx + Beyond("rIns") - Beyond("lIns"), dy + Beyond("bIns") - Beyond("tIns"));
            (across, down) = (across + Beyond("rIns") + Beyond("lIns"), down + Beyond("bIns") + Beyond("tIns"));
        }
        var (sin, cos) = Math.SinCos(look.Turn * Math.PI / 180);
        if (framed)
        {
            if (!upright)
                (dx, dy) = (dx * cos - dy * sin, dx * sin + dy * cos);
            dx += (Math.Abs(w * cos) + Math.Abs(h * sin) - w) / 2;
            dy += (Math.Abs(w * sin) + Math.Abs(h * cos) - h) / 2;
        }
        var (left, top, right, bottom) = (w / 2 + dx - across, h / 2 + dy - down, w / 2 + dx + across, h / 2 + dy + down);
        if (look.Mirrored)
            (left, right) = (w - right, w - left);
        var (own, turn) = (look.Drawn, upright && Math.Abs(look.Turn % 360) > 0.001 ? -look.Turn : 0);
        return Math.Abs(left - own.TextLeft * 750) + Math.Abs(top - own.TextTop * 750) + Math.Abs(right - own.TextRight * 750) + Math.Abs(bottom - own.TextBottom * 750) > 4
            ? ((left, top, right, bottom), turn) : turn != 0 ? (null, turn) : null;
    }

    static XAttribute? Decorative(XElement shape) =>
        SlideRenderer.Identity(shape)?.Descendants().FirstOrDefault(e => e.Name.LocalName == "decorative").Bool("val") == true ? new XAttribute(OdfNs.Loext + "decorative", "true") : null;

    /// <summary>The way the lines run, where they do not run across, and how high they are: the shape's style says it as if it were its paragraphs'.</summary>
    /// <param name="frame">Whether it is a frame of text, whose lines LibreOffice turns by the common word alone, and only to run down (measured).</param>
    XElement? Direction(TextRenderer.Looks words, bool frame = false)
    {
        XAttribute[] runs = words.Attribute("vert") switch
        {
            "vert" when frame => [new XAttribute(OdfNs.Style + "writing-mode", "tb-rl"), new XAttribute(OdfNs.Loext + "writing-mode", "tb-rl90")],
            "vert" => [new XAttribute(OdfNs.Style + "writing-mode", "sideways-rl"), new XAttribute(OdfNs.Loext + "writing-mode", "tb-rl90")],
            "vert270" => [new XAttribute(OdfNs.Style + "writing-mode", "sideways-lr"), new XAttribute(OdfNs.Loext + "writing-mode", "bt-lr")],
            "eaVert" or "wordArtVert" or "wordArtVertRtl" => [new XAttribute(OdfNs.Style + "writing-mode", "tb-rl")],
            "mongolianVert" => [new XAttribute(OdfNs.Style + "writing-mode", "tb-lr")],
            _ when words.Attribute(Docx.Wml.Own + "wide") == "ctr" => [new XAttribute(OdfNs.Fo + "text-align", "center")],
            _ => [],
        };
        var even = Even != true && words.Element("extLst")?.Elements().Any(e => e.Str("uri") == TextRenderer.EvenLines) == true ? true : Even;
        return runs.Length > 0 || even != null ? new XElement(OdfNs.Style + "paragraph-properties", runs, even != null ? new XAttribute(OdfNs.Style + "font-independent-line-spacing", even.Value ? "true" : "false") : null) : null;
    }

    /// <summary>What a shape says whose text may be shrunk to it but is not, although it is too high for it.</summary>
    internal sealed class Overfull;

    /// <summary>How far a text is shrunk to its shape, which the shape itself says.</summary>
    static IEnumerable<XAttribute> Scale(TextRenderer.Looks words, XElement shape)
    {
        // No format of others has a name for text that is shrunk only from the next change on.
        if (shape.Annotation<Overfull>() != null)
            yield return new XAttribute(Ns.A + "normAutofit", 1);
        if (words.Element("noAutofit", "normAutofit", "spAutoFit") is not { Name.LocalName: "normAutofit" } fit)
            yield break;
        if (fit.Long("fontScale") is { } scale and < 100000)
            yield return new XAttribute(OdfNs.Loext + "fit-to-size-font-scale", OdfUnits.PercentText(scale / 100000.0));
        // How much closer the lines stand no format of others has a name for.
        if (fit.Long("lnSpcReduction") is { } closer and > 0)
            yield return new XAttribute(Ns.A + "lnSpcReduction", closer);
    }

    /// <summary>
    /// Half the width of the line around a shape of Word's, by which Word keeps its text away from it, drawn or not. LibreOffice does the same for lines that are drawn,
    /// but where the words are a frame of the text (measured).
    /// </summary>
    static double Kept(XElement shape, ShapeLook look, bool apart) =>
        look.Outline is { WidthEmu: > 0 and var width } line && (apart || !line.Visible) && shape.Annotation<Docx.Drawings.Shaped>() != null
        && (shape.Element(Ns.P + "spPr")?.Element(Ns.A + "ln")?.Attribute("w") != null || shape.Element(Ns.P + "style")?.Element(Ns.A + "lnRef").Int("idx") is > 0) ? width / OdfUnits.EmuPerPoint / 2 : 0;

    /// <summary>How much wider the words of a diagram may be: their size is chosen so that they just fit, by letters as wide as they are, not as a printer sets them.</summary>
    static double Spare(XElement shape) => shape.Name.LocalName == "sp" && shape.Name.Namespace != Ns.P ? 0.25 : 0;

    /// <summary>
    /// The insets of a text by the padding that holds each, for its left, top, right and bottom. LibreOffice counts the sides from the text, whose left is where its
    /// lines begin, also where they run down or up; where they run up in a frame of a text that is their end (measured). Office counts them from the page.
    /// </summary>
    /// <param name="apart">Whether the words are a frame of a text.</param>
    public static (string Left, string Top, string Right, string Bottom) Sides(string? direction, bool apart) => direction switch
    {
        "vert" or "eaVert" or "wordArtVert" or "wordArtVertRtl" => ("tIns", "rIns", "bIns", "lIns"),
        "vert270" when !apart => ("bIns", "lIns", "tIns", "rIns"),
        "vert270" or "mongolianVert" => ("tIns", "lIns", "bIns", "rIns"),
        _ => ("lIns", "tIns", "rIns", "bIns"),
    };

    static double Inset(TextRenderer.Looks words, string name) => words.Inset(name, name is "lIns" or "rIns" ? 91440 : 45720);

    /// <summary>The same with what the words keep more, or less, which makes no distance a negative one.</summary>
    static double Padding(TextRenderer.Looks words, string name, double more) => Inset(words, name) is var inset ? Math.Max(Math.Min(0, inset), inset + more) : 0;

    /// <summary>How a text stands in its shape.</summary>
    /// <param name="frame">Whether the shape is a frame, whose lines break unless it grows with them.</param>
    /// <param name="more">How much further from its edges it stands.</param>
    /// <param name="spare">How much its lines may go beyond that on either side.</param>
    /// <param name="apart">Whether the words are a frame of the text the shape is in.</param>
    /// <param name="cut">Whether what finds no room is not shown, though the shape does not say so: Word's do so all.</param>
    public static IEnumerable<XObject> Body(TextRenderer.Looks words, bool frame, double more = 0, double spare = 0, bool apart = false, bool cut = false)
    {
        var (left, top, right, bottom) = Sides(words.Attribute("vert"), apart);
        XAttribute Room(string side, string name, double less = 0) => new(OdfNs.Fo + ("padding-" + side), OdfUnits.Text(Padding(words, name, more - less)) + "pt");
        yield return Room("left", left, spare);
        yield return Room("right", right, spare);
        yield return Room("top", top);
        yield return Room("bottom", bottom);
        if (Rest(words) is { } rest)
            yield return rest;
        var single = words.Attribute("wrap") == "none";
        var (anchor, central, along) = (words.Attribute("anchor"), words.Attribute("anchorCtr") is "1" or "true", single ? words.Paragraphs().FirstOrDefault()?.Attribute("algn") : null);
        if (!apart && words.Attribute("vert") is "eaVert" or "wordArtVert" or "wordArtVertRtl")
        {
            // Lines that run down without their letters being turned: the first stands at the right, and the words go by the shape, not by the text (measured).
            yield return new XAttribute(Draw("textarea-vertical-align"), central ? "middle" : !single ? "justify" : along switch { "ctr" => "middle", "r" => "bottom", _ => "top" });
            yield return new XAttribute(Draw("textarea-horizontal-align"), anchor switch { "ctr" => "center", "b" => "left", _ => "right" });
        }
        else
        {
            yield return new XAttribute(Draw("textarea-vertical-align"), anchor switch { "ctr" => "middle", "b" => "bottom", "just" or "dist" => "justify", _ => "top" });
            yield return new XAttribute(Draw("textarea-horizontal-align"), central ? "center" : words.Attribute(Docx.Wml.Own + "block") is { } block ? block == "l" ? "left" : "right"
                // Where lines wider than the shape stand is said by the shape's own alignment in files of other programs (see Direction), whatever its paragraphs' is.
                : !single || words.Attribute(Docx.Wml.Own + "wide") != null ? "justify" : along switch { "ctr" => "center", "r" => "right", _ => "left" });
        }
        yield return new XAttribute(OdfNs.Fo + "wrap-option", single ? "no-wrap" : "wrap");
        var fit = words.Element("noAutofit", "normAutofit", "spAutoFit")?.Name.LocalName;
        // Lines that find no room are not shown then, the first standing at the top whatever is said of it (measured).
        if (words.Attribute("vertOverflow") is "clip" or "ellipsis" || cut && fit != "spAutoFit")
            yield return new XAttribute(OdfNs.Style + "overflow-behavior", "clip");
        yield return new XAttribute(Draw("auto-grow-height"), fit == "spAutoFit" ? "true" : "false");
        if (fit == "spAutoFit" && long.TryParse(words.Attribute(Docx.Wml.Own + "least"), out var least))
            yield return new XAttribute(OdfNs.Fo + "min-height", OdfUnits.PointText(least / OdfUnits.EmuPerPoint));
        yield return new XAttribute(Draw("auto-grow-width"), frame && single ? "true" : "false");
        yield return new XAttribute(OdfNs.Style + "shrink-to-fit", fit == "normAutofit" ? "true" : "false");
        if (fit == "normAutofit")
            yield return new XAttribute(Draw("fit-to-size"), "false");
        if (int.TryParse(words.Attribute("numCol"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var count) && count > 1)
            yield return new XElement(OdfNs.Style + "columns", new XAttribute(OdfNs.Fo + "column-count", count), new XAttribute(OdfNs.Fo + "column-gap", OdfUnits.PointText(words.Inset("spcCol", 0))));
    }

    /// <summary>A line, or a connector that is straight, bent or curved; null for one no connector here can be.</summary>
    XElement? Connector(XElement shape, ShapeLook look)
    {
        const double Px = 9525;
        var (sin, cos) = Math.SinCos(look.Turn * Math.PI / 180);
        // The points of the path on the page.
        (double X, double Y) Placed((double X, double Y) p)
        {
            var (dx, dy) = ((look.Mirrored ? look.Box.W - p.X * Px : p.X * Px) - look.Box.W / 2, p.Y * Px - look.Box.H / 2);
            return ((look.Box.X + look.Box.W / 2 + dx * cos - dy * sin) / OdfUnits.EmuPerPoint, (look.Box.Y + look.Box.H / 2 + dx * sin + dy * cos) / OdfUnits.EmuPerPoint);
        }
        var steps = look.Drawn.Paths.SelectMany(p => OdfGeometryWriter.Steps(p.Segments)).Select(s => (s.Command, Points: s.Points.Select(Placed).ToArray())).Where(s => s.Points.Length > 0).ToList();
        if (steps.Count < 2)
            return null;
        var (from, to) = (steps[0].Points[^1], steps[^1].Points[^1]);
        var straight = look.Preset != null && Lines.Contains(look.Preset);
        var bent = look.Preset?.StartsWith("bent", StringComparison.Ordinal) == true;
        if (bent && steps.Skip(1).Zip(steps, (a, b) => (A: a.Points[^1], B: b.Points[^1])).Any(p => Math.Abs(p.A.X - p.B.X) > 0.05 && Math.Abs(p.A.Y - p.B.Y) > 0.05))
            return null;
        var properties = new XElement(OdfNs.Style + "graphic-properties", new XAttribute(Draw("fill"), "none"), paint.Line(look.Outline, ends: true),
            OdfPaintWriter.Effects(look.Effects, sheet.Slide.Colors, look.Turn, look.Mirrored), Decorative(shape));
        var held = shape.Element(Ns.P + "nvCxnSpPr")?.Element(Ns.P + "cNvCxnSpPr");
        var ends = new List<XAttribute>();
        foreach (var (name, side) in new[] { ("stCxn", "start"), ("endCxn", "end") })
        {
            if (held?.Element(Ns.A + name) is { } end && end.Str("id") is { } id && sheet.Known.TryGetValue(id, out var other) && sheet.Name(id) is { } called && OdfGeometryWriter.Glue(other, end.Int("idx") ?? 0) is { } glue)
                ends.AddRange([new XAttribute(Draw(side + "-shape"), called), new XAttribute(Draw(side + "-glue-point"), glue)]);
        }
        if (straight && ends.Count == 0)
        {
            return new XElement(Draw("line"), Styled(shape, empty: false, properties), new XAttribute(Svg("x1"), Length(from.X)), new XAttribute(Svg("y1"), Length(from.Y)),
                new XAttribute(Svg("x2"), Length(to.X)), new XAttribute(Svg("y2"), Length(to.Y)));
        }
        // The way is told in hundredths of a millimeter, and its ends as finely: a way that ends elsewhere is not followed.
        static long Hundredths(double points) => (long)Math.Round(points * 2540 / 72);
        static string Metric(double points) => OdfUnits.Text(Hundredths(points) / 1000.0, 3) + "cm";
        var all = steps.SelectMany(s => s.Points).ToList();
        var way = string.Concat(steps.Select(s => s.Command + string.Join(' ', s.Points.Select(p => $"{Hundredths(p.X)} {Hundredths(p.Y)}"))));
        return new XElement(Draw("connector"), Styled(shape, empty: false, properties), new XAttribute(Draw("type"), straight ? "line" : bent ? "standard" : "curve"),
            new XAttribute(Svg("x1"), Metric(from.X)), new XAttribute(Svg("y1"), Metric(from.Y)), new XAttribute(Svg("x2"), Metric(to.X)), new XAttribute(Svg("y2"), Metric(to.Y)), ends, new XAttribute(Svg("d"), way),
            new XAttribute(Svg("viewBox"), $"0 0 {Hundredths(all.Max(p => p.X) - all.Min(p => p.X)) + 1} {Hundredths(all.Max(p => p.Y) - all.Min(p => p.Y)) + 1}"));
    }

    /// <summary>The bytes of the picture a blip names; the drawing's where it has one, null for none that is at hand.</summary>
    byte[]? Bytes(XElement blip, bool plain = false)
    {
        var vector = plain ? null : blip.Descendants(Ns.Asvg + "svgBlip").FirstOrDefault()?.Attribute(Ns.R + "embed")?.Value;
        foreach (var id in new[] { vector, blip.Attribute(Ns.R + "embed")?.Value })
        {
            // A label's picture may be one of the master's for a slide's text.
            if ((context.Holder(blip) is { } holder ? Target(id, holder) : Target(id)) is { } part)
                return context.Package.ReadBytes(part);
        }
        return null;
    }

    /// <summary>The part a relationship of the shapes' part leads to, where it is there.</summary>
    string? Target(string? id) => Target(id, sheet.Part);

    string? Target(string? id, string holder) => id is { Length: > 0 } && context.Package.Relationship(holder, id) is { External: false } relation && context.Package.Exists(relation.Target) ? relation.Target : null;

    /// <summary>A picture: a frame with the picture in it, or a shape filled with it where it has another outline than its box.</summary>
    /// <param name="named">Whose name and place among the placeholders it has, where that is not its own.</param>
    XElement? Picture(XElement shape, SlideRenderer.Placement placement, XElement? named = null)
    {
        named ??= shape;
        if (sheet.Renderer.Look(shape, sheet.Part, placement, sheet.Held) is not { } look)
            return null;
        if (shape.Element(Ns.P + "blipFill") is not { } fill || fill.Element(Ns.A + "blip") is not { } blip)
            return null;
        var (width, height) = (look.Box.W / OdfUnits.EmuPerPoint, look.Box.H / OdfUnits.EmuPerPoint);
        var shown = sheet.Renderer.PictureOf(shape, sheet.Part);
        var colors = sheet.Slide.Colors;
        var media = Media(shape);
        var effects = OdfPaintWriter.Effects(look.Effects, colors, look.Turn, look.Mirrored).ToList();
        if (shown is { Tiling: not null } || look.Preset != "rect" && media == null || shown != null && shown.FillRect != default)
        {
            // Anything but the picture alone in its box is a shape the picture fills.
            if (shown == null)
                return null;
            var filled = new XElement(OdfNs.Style + "graphic-properties", paint.Fill(shown, look), paint.Line(look.Outline, ends: false), effects, Decorative(shape));
            return Named(new XElement(Draw("custom-shape"), Styled(named, empty: false, filled), Place(look.Box, look.Turn), OdfGeometryWriter.Write(look)), named, first: true);
        }
        var (drawing, bytes) = (Bytes(blip), Bytes(blip, plain: true));
        if (drawing == null && media == null)
            return Linked(blip) is { } far ? Named(new XElement(Draw("frame"), Styled(named, empty: false, Pictured(look, null, null, colors, effects, shape)), Place(look.Box, look.Turn),
                new XElement(Draw("image"), OdfOutput.Link(far))), named, first: false) : null;
        var tones = Tones(blip);
        var pictures = new List<byte[]>();
        if (tones == null && drawing != null && OdfPixels.Baked(bytes ?? drawing, default, false, shown?.Filter) is { } baked)
            pictures.Add(baked);
        else
            pictures.AddRange(new[] { drawing, bytes }.OfType<byte[]>().DistinctBy(b => b.Length));
        var properties = Pictured(look, shown, tones ?? [], colors, effects, shape);
        var box = look.Box;
        XAttribute? parent = null, spared = null;
        if (owned && standing != null && Framing(look.Outline) is var (line, thick))
        {
            // The line round a picture of the text itself is its frame's, which holds it, and so is its shadow. What other programs draw in a text has neither: Word's pictures, which
            // stand where they are said to only as such, have those of a shape.
            parent = new XAttribute(OdfNs.Style + "parent-style-name", "Graphics");
            properties.Attributes().Where(a => a.Name == Draw("stroke") || a.Name.Namespace == OdfNs.Svg && a.Name.LocalName.StartsWith("stroke", StringComparison.Ordinal)).Remove();
            properties.Add(thick > 0 ? null : new XAttribute(Draw("stroke"), "none"), line, Thrown(effects, out var shade));
            var more = thick * OdfUnits.EmuPerPoint;
            box = (box.X - more / 2, box.Y - more / 2, box.W + more, box.H + more);
            if (shade != default && look.Turn == 0)
            {
                const double Emu = OdfUnits.EmuPerPoint;
                box = (box.X - shade.Left * Emu, box.Y - shade.Top * Emu, box.W + (shade.Left + shade.Right) * Emu, box.H + (shade.Top + shade.Bottom) * Emu);
                var stands = standing;
                standing = around => Less(stands(around), shade, out spared);
            }
        }
        var styled = Styled(named, empty: false, parent, properties).ToList();
        return Named(new XElement(Draw("frame"), styled, Place(box, look.Turn), spared, media,
            pictures.Select(p => new XElement(Draw("image"), OdfOutput.Link(output.Picture(p))))), named, first: false,
            OdfAreas.Write(SlideRenderer.Identity(shape), pictures.Count > 0 && OdfPictures.Size(pictures[0]) is { Width: > 0, Height: > 0 } own ? own : (width, height), link => sheet.Leads != null ? sheet.Leads(link) : Address(link)));
    }

    /// <summary>The address of a picture that is not kept in the file.</summary>
    string? Linked(XElement blip) => blip.Attribute(Ns.R + "link")?.Value is { } id && context.Package.Relationship(sheet.Part, id) is { External: true, Target: var far } ? far : null;

    /// <summary>A picture's properties: its background and line, what is cut off, and its tones.</summary>
    XElement Pictured(ShapeLook look, PictureFill? shown, IEnumerable<XAttribute>? tones, ColorContext colors, List<XAttribute> effects, XElement shape)
    {
        var properties = new XElement(OdfNs.Style + "graphic-properties", paint.Fill(look.Fill, look.Box.W / OdfUnits.EmuPerPoint, look.Box.H / OdfUnits.EmuPerPoint), paint.Line(look.Outline, ends: false), effects,
            Decorative(shape), new XAttribute(OdfNs.Style + "mirror", look.Mirrored ? "horizontal" : "none"));
        if (shown is { SourceRect: var cut } && cut != default && shape.Element(Ns.P + "blipFill")?.Element(Ns.A + "blip") is { } blip && (Bytes(blip, plain: true) ?? Bytes(blip)) is { } bytes && OdfPictures.Size(bytes) is var (w, h))
            properties.Add(new XAttribute(OdfNs.Fo + "clip", $"rect({Length(cut.T * h)}, {Length(cut.R * w)}, {Length(cut.B * h)}, {Length(cut.L * w)})"));
        properties.Add(tones);
        return properties;
    }

    /// <summary>What the picture's color effects are here; empty for none, null for those only its pixels can tell.</summary>
    static List<XAttribute>? Tones(XElement blip)
    {
        var result = new List<XAttribute>();
        foreach (var effect in blip.Elements().Where(e => e.Name.Namespace == Ns.A && e.Name.LocalName is not "extLst"))
        {
            switch (effect.Name.LocalName)
            {
                case "grayscl":
                    result.Add(new XAttribute(Draw("color-mode"), "greyscale"));
                    break;
                case "biLevel" when (effect.Long("thresh") ?? 50000) == 50000:
                    result.Add(new XAttribute(Draw("color-mode"), "mono"));
                    break;
                case "alphaModFix":
                    result.Add(new XAttribute(Draw("image-opacity"), OdfUnits.PercentText((effect.Long("amt") ?? 100000) / 100000.0)));
                    break;
                case "lum":
                    result.Add(new XAttribute(Draw("luminance"), OdfUnits.PercentText((effect.Long("bright") ?? 0) / 100000.0)));
                    result.Add(new XAttribute(Draw("contrast"), OdfUnits.PercentText((effect.Long("contrast") ?? 0) / 100000.0)));
                    break;
                default:
                    return null;
            }
        }
        return result.DistinctBy(a => a.Name).Count() == result.Count ? result : null;
    }
}
