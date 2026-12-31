using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Docx.Layout;
using FreeSlate.Equations;
using FreeSlate.Opc;
using FreeSlate.Pptx;

namespace FreeSlate.Odf;

// What stands in the lines or beside the text without being letters: pictures, shapes and boxes of text, paragraphs and tables in frames, formulas.
sealed partial class OdtWriter
{
    static XName Draw(string name) => OdfNs.Draw + name;
    static XName Svg(string name) => OdfNs.Svg + name;

    OdfShapeWriter Shapes => shapes ??= new OdfShapeWriter(output, drawings.Presentation);
    OdfShapeWriter? shapes;
    readonly Dictionary<string, OdfShapeWriter.Sheet> sheets = new(StringComparer.Ordinal);

    /// <summary>What the drawings of a part of the document are drawn on.</summary>
    OdfShapeWriter.Sheet SheetOf(string part)
    {
        if (sheets.TryGetValue(part, out var known))
            return known;
        var renderer = drawings.Renderer(part);
        return sheets[part] = new OdfShapeWriter.Sheet(renderer, renderer.Page, part, Held: false, Prefix: null)
        {
            Leads = link => (string?)link.Attribute(Ns.R + "id") is { Length: > 0 } id && context.Package.Relationship(part, id) is { External: true } to ? Flow.Address(to.Target) : null,
        };
    }

    /// <summary>The picture a drawing shows; null for one that is none.</summary>
    byte[]? PictureOf(XElement drawn, string? part)
    {
        var id = (string?)drawn.DescendantsAndSelf(Vml.V + "imagedata").FirstOrDefault()?.Attribute(Ns.R + "id") ?? (string?)drawn.DescendantsAndSelf(Ns.A + "blip").FirstOrDefault()?.Attribute(Ns.R + "embed")
                 ?? (string?)drawn.DescendantsAndSelf(Ns.Asvg + "svgBlip").FirstOrDefault()?.Attribute(Ns.R + "embed");
        return part != null && id is { Length: > 0 } && context.Package.Relationship(part, id) is { External: false } to && context.Package.Exists(to.Target) ? context.Package.ReadBytes(to.Target) : null;
    }

    /// <summary>The places of the drawings beside the text one over the other, from the lowest on: those of the headers lie below all of the text.</summary>
    Dictionary<(bool Text, long Height), int> Pile => pile ??= ReadPile();
    Dictionary<(bool Text, long Height), int>? pile;

    /// <summary>The boxes that the text of others runs on in: the chain and the place in it.</summary>
    readonly HashSet<(string Chain, int Place)> links = [];

    Dictionary<(bool, long), int> ReadPile()
    {
        var heights = new SortedSet<(bool, long)>();
        foreach (var part in Sections.SelectMany(s => s.Headers.Values.Concat(s.Footers.Values)).Distinct(StringComparer.Ordinal).Prepend(context.MainPart))
        {
            var root = context.Load(part).Root;
            foreach (var e in root?.Descendants() ?? [])
            {
                var anchors = e.Name == Drawings.Wp + "anchor" ? [e] : e.Name == W + "pict" || e.Name == W + "object" ? Vml.ToDrawings(e, context.FontLocator).ToList() : [];
                foreach (var drawing in anchors)
                {
                    if (drawing.Name == Drawings.Wp + "anchor")
                        heights.Add((part == context.MainPart, context.StackingOrder(drawing)));
                    foreach (var box in drawing.Descendants(Drawings.Wps + "linkedTxbx"))
                        links.Add(ChainOf(box));
                }
            }
        }
        return heights.Select((height, i) => (height, i)).ToDictionary(h => h.height, h => h.i);
    }

    static (string Chain, int Place) ChainOf(XElement link) => ((string?)link.Attribute("id") ?? "", OdfUnits.Whole((string?)link.Attribute("seq")) ?? 1);

    /// <summary>The names of the frames: each has one of its own.</summary>
    readonly Dictionary<string, int> frameNames = new(StringComparer.Ordinal);

    string FrameName(string? wanted, string otherwise)
    {
        var name = wanted is { Length: > 0 } ? wanted : otherwise;
        while (!frameNames.TryAdd(name, 1))
            name = $"{(wanted is { Length: > 0 } ? wanted : otherwise)} ({(frameNames[wanted is { Length: > 0 } ? wanted : otherwise] += 1).ToString(CultureInfo.InvariantCulture)})";
        return name;
    }

    /// <summary>Where a part of the page's text begins and how wide it is, on a page with an odd number.</summary>
    (double Left, double Width) TextOf(SectionProperties section)
    {
        var top = Set("gutterAtTop");
        var left = section.Left + (top || section.Element.Child("rtlGutter").OnOff() == true ? 0 : section.Gutter);
        return (left, Math.Max(1, section.PageWidth - section.Left - section.Right - (top ? 0 : section.Gutter)));
    }

    /// <summary>What a frame of the text says that has neither a line nor room of its own round what it holds.</summary>
    static IEnumerable<XAttribute> Bare() =>
    [
        new(Fo("border"), "none"), new(Fo("padding"), "0pt"), new(Fo("background-color"), "transparent"), new(Draw("fill"), "none"), new(Draw("stroke"), "none"), new(Style("shadow"), "none"),
        new(Style("number-wrapped-paragraphs"), "no-limit"),
    ];

    /// <summary>
    /// The lines round all paragraphs of a frame, by their sides. Null where they are not alike, where a line stands between the paragraphs, or where indents or
    /// room above the first one keep them from the frame's edges.
    /// </summary>
    Dictionary<string, BorderLine>? Around(List<ParagraphFormat> looks)
    {
        if (looks[0].Borders is not { } borders || borders.Attributes().Any(a => !a.IsNamespaceDeclaration) || looks[0] is not { Before: null or <= 0, BeforeAuto: null or false }
            || looks.Exists(look => !XNode.DeepEquals(look.Borders, borders) || look is not { Left: null or 0, Right: null or 0, FirstLine: null or >= 0 } || LevelOf(look, null) != null))
            return null;
        var lines = new Dictionary<string, BorderLine>(StringComparer.Ordinal);
        foreach (var side in borders.Elements())
        {
            if (BorderLine.Read(side) is not { Visible: true } line)
                continue;
            if (side.Name.LocalName is "between" or "bar" || line is { Shadow: true } or { Strokes: not null })
                return null;
            lines[side.Name.LocalName switch { "start" => "left", "end" => "right", var name => name }] = line;
        }
        return lines.Count > 0 ? lines : null;
    }

    /// <summary>How far others keep from it.</summary>
    static IEnumerable<XAttribute> Room(double left, double top, double right, double bottom) =>
        [new(Fo("margin-left"), Points(Math.Max(0, left))), new(Fo("margin-top"), Points(Math.Max(0, top))), new(Fo("margin-right"), Points(Math.Max(0, right))), new(Fo("margin-bottom"), Points(Math.Max(0, bottom)))];

    sealed partial class Flow
    {
        // Drawings.

        static bool Hidden(XElement drawing) => (string?)drawing.Element(Drawings.Wp + "docPr")?.Attribute("hidden") is "1" or "true";

        /// <summary>The drawings of a run, as the layout takes them from it.</summary>
        List<XElement> Taken(XElement e)
        {
            if (e.Name != W + "drawing")
                return [.. Vml.ToDrawings(e, writer.context.FontLocator), .. e.Elements(W + "drawing").SelectMany(d => d.Elements())];
            var result = new List<XElement>();
            foreach (var own in e.Elements())
            {
                // A picture that floats within a box of text stands in its line there.
                var drawing = own.Name == Drawings.Wp + "anchor" && Drawings.IsPicture(own) && !Hidden(own) && e.Ancestors(W + "txbxContent").Any() ? Drawings.InLine(own) : own;
                if (writer.context.Profile.TurnedDrawingsSwapSides && Drawings.TurnedAcross(drawing))
                    drawing.SetAttributeValue(Drawings.SwappedTurn, "1");
                result.Add(drawing);
            }
            return result;
        }

        /// <summary>How far a run's drawing stands above the baseline where it says so in points (see DrawingInline.Raised).</summary>
        static double? Lift(XElement run, XElement drawing) =>
            run.OwnNumber("raise") is { } raise ? raise - (run.OwnNumber("sinks") ?? 0) * Drawings.Extent(drawing).Height : null;

        /// <summary>Puts the drawings of a run into its line, or beside the text at this place.</summary>
        void Drawn(XElement e, Line line, string? style, RunFormat format)
        {
            foreach (var drawing in Taken(e))
            {
                var inline = drawing.Name == Drawings.Wp + "inline";
                if (!inline && (drawing.Name != Drawings.Wp + "anchor" || Hidden(drawing)) || Frame(drawing, line, format, inline, inline ? (Lift(e, drawing) ?? format.Position ?? 0, (string?)e.Attribute(Wml.Own + "at")) : default) is not { } made)
                    continue;
                if (e.Name == W + "object")
                {
                    Hold(e, made);
                    writer.Hand(e, made);
                }
                if (inline)
                    line.Put(style, made);
                else
                    line.Stand(made);
            }
        }

        /// <summary>Puts the document of another program into the frame that shows its picture.</summary>
        void Hold(XElement holder, XElement made)
        {
            var (ole, own) = (holder.Element(Vml.O + "OLEObject"), holder.Child("objectEmbed"));
            var id = (string?)(ole ?? own)?.Attribute(Ns.R + "id");
            if (id is not { Length: > 0 } || writer.context.Package.Relationship(Part, id) is not { External: false } to || !writer.context.Package.Exists(to.Target)
                || made.DescendantsAndSelf(Draw("frame")).Select(f => f.Element(Draw("image"))).FirstOrDefault(i => i != null) is not { } picture)
                return;
            if (writer.Shapes.Embedded(to.Target, (string?)ole?.Attribute("ProgID") ?? own.Attr("progId") ?? "") is { } document)
                picture.AddBeforeSelf(document);
        }

        /// <summary>A drawing as a frame, a shape or a group of them that stands in the line or beside the text; null for one that shows nothing.</summary>
        /// <param name="raised">How far one in the line stands above the baseline, or what of the letters around it it stands at.</param>
        XElement? Frame(XElement drawing, Line line, RunFormat format, bool inline, (double Points, string? At) raised)
        {
            var (shapes, sheet) = (writer.Shapes, writer.SheetOf(Part));
            var pile = writer.Pile;
            var box = new DrawingBox(drawing);
            var stands = inline ? null : StandingOf(drawing, line.Look.Format, format);
            var (width, height) = stands != null ? (stands.Width, stands.Height) : Extent(drawing);
            if (inline && (string?)drawing.Attribute(Vml.Rule) is { } rule)
            {
                // A rule across the text takes its share of the room, and its paragraph does not say where it stands.
                if (OdfUnits.Number(rule) is > 0 and var share)
                    width = share * Math.Max(1, Width - (line.Look.Format.Left ?? 0) - (line.Look.Format.Right ?? 0));
                line.Aligned = (string?)drawing.Attribute(Vml.RuleAlign) is ("center" or "right") and var side ? side : "left";
            }
            if (writer.drawings.Element(new PlacedDrawing(drawing, Part, stands?.X ?? 0, stands?.Y ?? 0, width, height)) is not { } shape)
                return null;

            // Its name and what is said of it.
            var words = drawing.Descendants(Drawings.Wps + "wsp").FirstOrDefault();
            var chain = words != null && shape.Name == Ns.P + "sp" ? ChainAt(words) : null;
            if (SlideRenderer.Identity(shape) is { } identity)
            {
                var said = drawing.Element(Drawings.Wp + "docPr");
                identity.SetAttributeValue("name", chain is var (id, place) ? ChainName(id, place) : writer.FrameName((string?)said?.Attribute("name"), shape.Name.LocalName switch { "pic" => "Picture", "grpSp" => "Group", _ => "Shape" }));
                foreach (var name in new[] { "descr", "title" })
                {
                    if ((string?)said?.Attribute(name) is { Length: > 0 } value)
                        identity.SetAttributeValue(name, value);
                }
                if (said?.Element(Ns.A + "extLst") is { } more && identity.Element(Ns.A + "extLst") == null)
                    identity.Add(new XElement(more));
            }
            Speak(shape, drawing, width, height);

            // How much of the room it takes in the text lies beyond its box: its turn, its line, its effects.
            var alone = shape.Name.LocalName is "sp" or "cxnSp" or "pic";
            var look = alone ? OdfShapeWriter.LookOf(shape, sheet) : null;
            var turn = look?.Turn ?? (Number(shape.Element(Ns.P + "grpSpPr")?.Element(Ns.A + "xfrm"), "rot") ?? 0) / 60000;
            // In LibreOffice the text keeps from half the line round a shape and from all the line round a picture that is drawn, and from the shadows of both (measured).
            var owned = (string?)drawing.Attribute(Wml.Own + "owned") == "1";
            var half = look?.Outline is { Visible: true } edge ? edge.WidthEmu / OdfUnits.EmuPerPoint / (shape.Name.LocalName == "pic" && !owned ? 1 : 2) : 0;
            var cast = look?.Effects != null && !owned && shape.Annotation<OdfShapeWriter.Told>() == null ? OdfShapeWriter.Reach(look, sheet) : null;
            XAttribute? spared = null;
            var bounds = new OdfPlace(0, 0, width, height, turn).Bounds;
            var (over, beneath) = inline && Drawings.InlineSwapped(drawing) ? ((width - height) / 2, (height - width) / 2) : (0, 0);
            var reach = (Left: Math.Max(0, over - bounds.Left), Top: Math.Max(0, beneath - bounds.Top), Right: Math.Max(0, bounds.Right - width + over), Bottom: Math.Max(0, bounds.Bottom - height + beneath));

            // What Word keeps round one in its line where that is less than it needs as it is turned, for which OpenDocument has no word.
            string? less = null;
            IEnumerable<XAttribute> Stands(double inside, (double Left, double Top, double Right, double Bottom)? around)
            {
                // A group has no box of its own but the one round its shapes.
                var (x, y) = (stands?.X ?? 0, stands?.Y ?? 0);
                (double Left, double Top, double Right, double Bottom) past = around is var (l, t, r, b) ? (l - x, t - y, x + width - r, y + height - b)
                    // In its line a turned one that is narrower than what Word keeps for it has the rest beside it.
                    : inline ? (bounds.Left - over, bounds.Top - beneath, width - bounds.Right - over, height - bounds.Bottom - beneath) : (-reach.Left, -reach.Top, -reach.Right, -reach.Bottom);
                if (stands != null)
                {
                    var (keep, effect) = (DrawingBox.Outward(box.Distance), DrawingBox.Outward(box.Effect));
                    var (left, top, right, bottom) = (keep.Left + effect.Left - half + past.Left, keep.Top + effect.Top - half + past.Top, keep.Right + effect.Right - half + past.Right, keep.Bottom + effect.Bottom - half + past.Bottom);
                    return Beside(stands, box, drawing, turn == 0 && alone && around == null, inside, (left, top, right, bottom), cast, ref spared);
                }
                // In its line it takes its box, standing on the line.
                var (whole, tall) = Drawings.Box(drawing);
                var (dx, dy) = Drawings.EffectOffset(drawing);
                var (wide, high) = Drawings.InlineSwapped(drawing) ? (height, width) : (width, height);
                var (before, above, behind, below) = (dx, dy, whole - wide - dx, tall - high - dy);
                if (turn != 0 && around == null && Math.Min(Math.Min(before + past.Left, above + past.Top), Math.Min(behind + past.Right, below + past.Bottom)) < -0.05)
                    less = string.Join(' ', ((double[])[before, above, behind, below]).Select(OdfUnits.PointText));
                return
                [
                    new XAttribute(Style("vertical-pos"), raised.At ?? (raised.Points != 0 ? "from-top" : "top")), new XAttribute(Style("vertical-rel"), raised.At != null ? "line" : "baseline"),
                    .. Room(before + past.Left - inside, above + past.Top - inside, behind + past.Right - inside, below + past.Bottom - inside),
                ];
            }

            XElement? made = null;
            if (shape.Annotation<OdfShapeWriter.Told>() is { } told)
            {
                made = shapes.Box(shape, sheet, told.Content, inside => Stands(inside, null), chain is var (id, place) && writer.links.Contains((id, place + 1)) ? ChainName(id, place + 1) : null);
                if (made != null && SlideRenderer.Identity(shape)?.Element(Ns.A + "hlinkClick") is { } link && sheet.Leads!(link) is { } to)
                    made = new XElement(Draw("a"), new XAttribute(OdfNs.XLink + "type", "simple"), new XAttribute(OdfNs.XLink + "href", to), made);
            }
            var held = shape.Name.LocalName == "pic" && owned && look != null && OdfShapeWriter.Framing(look.Outline) is var (_, thick) ? thick / 2 : 0;
            // What of the shape its words do not take at its left and right, in points.
            var (before, behind) = look is { Drawn: var drawn } ? (drawn.TextLeft * 0.75, width - drawn.TextRight * 0.75) : (0, 0);
            shapes.Adrift = alone && turn == 0 && stands?.Aligned switch { null => 0, "left" or "inside" => before, "right" or "outside" => behind, _ => Math.Abs(before - behind) } > 1;
            // A group in the line that begins below the top of its room is not shown at all by LibreOffice where that is much, and its words stand higher than their
            // shapes (measured). So its room is one of its shapes, though not seen, as LibreOffice itself has it for a canvas.
            var (offset, roomy) = (Drawings.EffectOffset(drawing), Drawings.Box(drawing));
            var sunk = inline && !alone && !writer.marking && offset.Top + OdfShapeWriter.Top(shape, sheet) > 2;
            made ??= shapes.InText(shape, sheet, around => Stands(held, sunk ? (-offset.Left, -offset.Top, roomy.Width - offset.Left, roomy.Height - offset.Top) : around), owned && shape.Name.LocalName == "pic");
            shapes.Adrift = false;
            if (made == null)
                return null;

            var frame = made;
            while (frame.Name == Draw("a") && frame.Elements().FirstOrDefault() is { } inner)
                frame = inner;
            if (sunk && frame.Elements().FirstOrDefault(e => e.Name.Namespace == OdfNs.Draw && e.Name.LocalName != "glue-point") is { } lowest)
                lowest.AddBeforeSelf(new XElement(Draw("rect"), new XAttribute(Draw("style-name"), output.Styles.Style("graphic", new XElement(Style("graphic-properties"), new XAttribute(Draw("fill"), "none"), new XAttribute(Draw("stroke"), "none")))),
                    new XAttribute(Svg("x"), Points(-offset.Left)), new XAttribute(Svg("y"), Points(-offset.Top)), new XAttribute(Svg("width"), Points(roomy.Width)), new XAttribute(Svg("height"), Points(roomy.Height)), new XAttribute(Wml.Own + "extent", "1")));
            writer.Hand(drawing, frame);
            if (spared != null)
                frame.Add(spared);
            if (inline)
            {
                frame.SetAttributeValue(Text("anchor-type"), "as-char");
                frame.SetAttributeValue(W + "effectExtent", less);
                frame.SetAttributeValue(Svg("x"), null);
                frame.SetAttributeValue(Svg("y"), raised.At == null && raised.Points != 0 ? Points(-raised.Points - (OdfUnits.Points((string?)frame.Attribute(Svg("height"))) ?? height)) : null);
                return made;
            }
            // Of what moves and turns one of the text's own LibreOffice takes the turn alone (see OdfWords.PlaceOf).
            if (owned && shape.Name.LocalName == "pic" && OdfPlace.Of(frame) is { Turn: not 0 } at)
            {
                frame.SetAttributeValue(Svg("x"), Points(at.X));
                frame.SetAttributeValue(Svg("y"), Points(at.Y));
                frame.SetAttributeValue(Draw("transform"), at.Turning);
            }
            frame.SetAttributeValue(Text("anchor-type"), "char");
            frame.SetAttributeValue(Draw("z-index"), pile.GetValueOrDefault((Part == writer.context.MainPart, writer.context.StackingOrder(drawing))));
            if (box.Polygon is { } outline)
            {
                var points = string.Join(' ', outline.Select(p => $"{(long)Math.Round(p.X * 21600)},{(long)Math.Round(p.Y * 21600)}"));
                if (frame.Name == Draw("frame") && frame.Element(Draw("image")) != null)
                    frame.Add(new XElement(Draw("contour-polygon"), new XAttribute(Svg("width"), Points(width)), new XAttribute(Svg("height"), Points(height)), new XAttribute(Svg("viewBox"), "0 0 21600 21600"),
                        new XAttribute(Draw("points"), points), new XAttribute(Draw("recreate-on-edit"), "false")));
                else
                    // Only pictures say what text keeps to: that of a shape is its own outline for other programs.
                    frame.SetAttributeValue(W + "wrapPolygon", points);
                // Word has the text keep nothing from the effects beside an outline. With them the text of other programs comes nearer to where Word has it.
                if (DrawingBox.Outward(box.Effect) is var (left, top, right, bottom) && left + top + right + bottom > 0)
                    frame.SetAttributeValue(W + "effectExtent", string.Join(' ', ((double[])[left, top, right, bottom]).Select(OdfUnits.PointText)));
            }
            return made;
        }

        static double? Number(XElement? element, string name) => OdfUnits.Number((string?)element?.Attribute(name));

        static string ChainName(string chain, int place) => $"Chain {chain}.{(place + 1).ToString(CultureInfo.InvariantCulture)}";

        /// <summary>The place of a box in a chain of them that one text runs through; null for one by itself.</summary>
        (string Chain, int Place)? ChainAt(XElement shape)
        {
            if (shape.Element(Drawings.Wps + "linkedTxbx") is { } link)
                return ChainOf(link);
            return (string?)shape.Element(Drawings.Wps + "txbx")?.Attribute("id") is { Length: > 0 } id && writer.links.Contains((id, 1)) ? (id, 0) : null;
        }

        /// <summary>The text of a box that is as high or as wide as its text makes it: Word shows it so, whatever size was saved for it. Null for others.</summary>
        List<Block>? TextOf(XElement drawing) => Drawings.TextBoxContent(drawing) != null && drawing.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData")?.Element(Drawings.Wps + "wsp")?.Element(Drawings.Wps + "bodyPr") is { } body
            && (TextBoxLayout.Grows(body) || (string?)body.Attribute("wrap") == "none") ? writer.Measured.TextBox(drawing) : null;

        /// <summary>The settings text beside that of a section is laid out under here: that of headers keeps to no grid.</summary>
        TextSettings SettingsAt(SectionProperties section) => Part == writer.context.MainPart ? Paginator.Under(section, writer.context, new TextSettings()) : new TextSettings();

        /// <summary>How large a drawing in a line is.</summary>
        (double Width, double Height) Extent(XElement drawing)
        {
            var (width, height) = Drawings.Extent(drawing);
            if (TextOf(drawing) is not { Count: > 0 } text)
                return (width, height);
            var placed = new PlacedDrawing(drawing, Part, 0, 0, width, height);
            var fitted = TextBoxLayout.FitToText(placed, text, placed.Body!, placed.Body!.Parent, new PageFields(1, "decimal", 0, 0), writer.Tables,
                SettingsAt(writer.SectionAt ?? writer.Sections[^1]) with { Vertical = false, TurnEastAsian = false }, writer.context.Theme);
            return (fitted.Width, fitted.Height);
        }

        /// <summary>Whether a drawing of a cell stands as if it were one of the text's: before Word 2013 one that is not laid out in its cell.</summary>
        bool Outside(XElement drawing) => Kind == FlowKind.Cell && writer.context.Profile.HonorsLayoutInCell && (string?)drawing.Attribute("layoutInCell") is "0" or "false";

        /// <summary>Where a drawing beside the text stands, by the words OpenDocument has for what that is measured from.</summary>
        /// <param name="X">How far its box, before its turn, lies from where that begins.</param>
        /// <param name="Free">How wide that is.</param>
        /// <param name="Aligned">How it is aligned in it; null for one that stands at a place.</param>
        sealed record Standing(string Across, double X, double Free, string? Aligned, string Down, double Y, double High, string? Upright, double Width, double Height);

        Standing StandingOf(XElement anchor, ParagraphFormat paragraph, RunFormat format)
        {
            var section = writer.SectionAt ?? writer.Sections[^1];
            var (left, text) = writer.TextOf(section);
            var (across, down) = (anchor.Element(Drawings.Wp + "positionH"), anchor.Element(Drawings.Wp + "positionV"));
            // Its paragraph is thought in the middle of the page, so that nothing has to be moved to stay on it.
            var top = (section.PageHeight - Drawings.Extent(anchor).Height) / 2 - DrawingBox.Points(down?.Element(Drawings.Wp + "posOffset")?.Value);
            // Before Word 2013 one that is not laid out in its cell stands as if it were one of the text's: its column is that of the page.
            var outside = Outside(anchor);
            var column = outside ? text : Width;
            var (inline, page) = (new AnchorInline(anchor, Part, format) { Indents = (paragraph.Left ?? 0, paragraph.Right ?? 0), Text = TextOf(anchor) }, new PageBox { Section = section, DisplayNumber = 1, TextLeft = left, TextWidth = text });
            // In a cell the cell is the page, inside its lines, and what it holds begins at its text; how far down that is nobody knows here.
            (double Left, double Width)? cell = Kind == FlowKind.Cell && !outside && !new DrawingBox(anchor).LeavesCell ? (left - Rim.Left, Rim.Left + column + Rim.Right) : null;
            var within = cell is var (from0, wide) ? new CellAnchor(inline, top, top) { Text = (left, column), Cell = (from0, wide), Content = (0, section.PageHeight), Inside = (from0, from0 + wide) } : null;
            var placed = Paginator.Fitted(Paginator.Anchored(inline, page, top, top, left, column, within, left, writer.context.Profile.AnchorsAsWord2010), inline, page, writer.Tables, SettingsAt(section), writer.context.Theme);
            var simple = (string?)anchor.Attribute("simplePos") is "1" or "true" && anchor.Element(Drawings.Wp + "simplePos") != null;
            var (from, start, free) = (simple ? "page" : (string?)across?.Attribute("relativeFrom")) switch
            {
                "column" => (outside ? "page-content" : "paragraph", left, column), "character" => ("char", left, 0.0),
                "page" or "leftMargin" or "rightMargin" or "insideMargin" or "outsideMargin" when cell is var (rim, room) => ("page", rim, room), _ when cell != null => ("paragraph", left, column),
                "page" => ("page", 0.0, section.PageWidth),
                "leftMargin" or "insideMargin" => ("page-start-margin", 0.0, 0.0), "rightMargin" or "outsideMargin" => ("page-end-margin", left + text, 0.0),
                _ => ("page-content", left, text),
            };
            var (below, begin, high) = (simple ? "page" : (string?)down?.Attribute("relativeFrom")) switch
            {
                "paragraph" => ("paragraph", top, 0.0), "line" => ("line", top, 0.0), _ when cell != null => ("page-content", 0.0, section.PageHeight), "page" => ("page", 0.0, section.PageHeight),
                "topMargin" or "bottomMargin" or "insideMargin" or "outsideMargin" => ("page", 0.0, 0.0),
                _ => ("page-content", section.Top, section.PageHeight - section.Top - section.Bottom),
            };
            string? Aligned(XElement? position, double room) => simple || room <= 0 ? null : position?.Element(Drawings.Wp + "align")?.Value.Trim() is { Length: > 0 } word ? word : null;
            return new Standing(from, placed.X - start, free, Aligned(across, free), below, placed.Y - begin, high, Aligned(down, high), placed.Width, placed.Height);
        }

        /// <summary>What the style of a drawing beside the text says of its place and of the text round it.</summary>
        /// <param name="straight">Whether it is one shape that is not turned: only such a one can be said to be aligned.</param>
        /// <param name="inside">How far it reaches beyond its box: a frame holds its line.</param>
        /// <param name="room">How far the text keeps from it.</param>
        /// <param name="cast">How far its shadow reaches, which other programs have the text keep from too.</param>
        /// <param name="spared">What is not said of its room for that.</param>
        IEnumerable<XAttribute> Beside(Standing at, DrawingBox box, XElement drawing, bool straight, double inside, (double Left, double Top, double Right, double Bottom) room, (double Left, double Top, double Right, double Bottom)? cast, ref XAttribute? spared)
        {
            var effect = DrawingBox.Outward(box.Effect);
            var (width, height) = (at.Width + 2 * inside, at.Height + 2 * inside);
            (room.Left, room.Top, room.Right, room.Bottom) = (Math.Max(0, room.Left), Math.Max(0, room.Top), Math.Max(0, room.Right), Math.Max(0, room.Bottom));
            var tight = box.Tight;
            string across = "from-left", down = "from-top";
            if (straight && at.Aligned != null)
            {
                // Word aligns it with its effects, but without what the text keeps from it.
                var (left, right) = (Math.Max(0, effect.Left - inside), Math.Max(0, effect.Right - inside));
                var (word, x, taken) = at.Aligned switch
                {
                    "left" or "inside" => (at.Aligned, left, room with { Left = left }), "right" or "outside" => (at.Aligned, at.Free - width - right, room with { Right = right }),
                    _ => ("center", (at.Free + room.Left - room.Right - width) / 2, room),
                };
                if (Math.Abs(x + inside - at.X) < 0.05)
                    (across, room) = (word, taken);
            }
            if (straight && at.Upright != null)
            {
                var (above, under) = (Math.Max(0, effect.Top - inside), Math.Max(0, effect.Bottom - inside));
                var (word, y, taken) = at.Upright switch
                {
                    "top" or "inside" => ("top", above, room with { Top = above }), "bottom" or "outside" => ("bottom", at.High - height - under, room with { Bottom = under }),
                    _ => ("middle", (at.High + room.Top - room.Bottom - height) / 2, room),
                };
                if (Math.Abs(y + inside - at.Y) < 0.05)
                    (down, room) = (word, taken);
            }
            if (cast is var (west, north, east, south) && box.Wraps)
            {
                // The sides one is aligned by keep what they say: that is where it stands.
                var free = (Left: across is "from-left" or "right" or "outside", Top: down is "from-top" or "bottom", Right: across is "from-left" or "left" or "inside", Bottom: down is "from-top" or "top");
                (west, north, east, south) = (free.Left ? Math.Min(west, room.Left) : 0, free.Top ? Math.Min(north, room.Top) : 0, free.Right ? Math.Min(east, room.Right) : 0, free.Bottom ? Math.Min(south, room.Bottom) : 0);
                room = (room.Left - west, room.Top - north, room.Right - east, room.Bottom - south);
                spared = OdfShapeWriter.Spared(west, north, east, south);
            }
            var celled = Kind == FlowKind.Cell && !Outside(drawing) && !new DrawingBox(drawing).LeavesCell;
            return
            [
                new(Style("horizontal-pos"), across), new(Style("horizontal-rel"), at.Across), new(Style("vertical-pos"), down), new(Style("vertical-rel"), at.Down), .. Room(room.Left, room.Top, room.Right, room.Bottom),
                new(Style("wrap"), box.TopAndBottom ? "none" : !box.Wraps ? "run-through" : box.Side switch { "left" => "left", "right" => "right", "largest" => "dynamic", _ => "parallel" }),
                new(Style("number-wrapped-paragraphs"), "no-limit"), new(Style("wrap-contour"), tight ? "true" : "false"), .. tight ? new XAttribute[] { new(Style("wrap-contour-mode"), box.Wrap!.Name.LocalName == "wrapThrough" ? "full" : "outside") } : [],
                new(Style("run-through"), (string?)drawing.Attribute("behindDoc") is "1" or "true" ? "background" : "foreground"), new(Style("flow-with-text"), celled ? "true" : "false"),
                new(Loext("allow-overlap"), (string?)drawing.Attribute("allowOverlap") is "0" or "false" ? "false" : "true"),
                new(Style("print-content"), drawing.Element(Docx.Drawings.Wp + "docPr")?.Attribute(Docx.Wml.Own + "unprinted") != null ? "false" : "true"),
            ];
        }

        /// <summary>Gives the shapes of a drawing the texts the document has for them.</summary>
        void Speak(XElement shape, XElement drawing, double width, double height)
        {
            foreach (var one in shape.DescendantsAndSelf(Ns.P + "sp").Where(s => s.Element(Ns.P + "txBody") == null).ToList())
            {
                if (one.Annotation<Drawings.Shaped>()?.Shape is not { } source)
                    continue;
                var (content, follows) = (source.Element(Drawings.Wps + "txbx")?.Element(W + "txbxContent"), source.Element(Drawings.Wps + "linkedTxbx") != null);
                if (content == null && !follows)
                    continue;
                var body = source.Element(Drawings.Wps + "bodyPr");
                var said = new XElement(Ns.P + "txBody", new XElement(Ns.A + "bodyPr", body?.Attributes(), body?.Elements().Select(e => new XElement(e))));
                if (content != null && body?.Element(Ns.A + "prstTxWarp") is { } warp && (string?)warp.Attribute("prst") is not (null or "textNoShape"))
                {
                    said.Add(Bent(content));
                    one.Add(said);
                    continue;
                }
                var (wide, high) = one == shape ? (width, height) : Drawings.ChildRect(drawing, source, 0, 0, width, height) is var (_, _, w, h) ? (w, h) : (width, height);
                var (left, top, right, bottom) = Drawings.ShapeTextRect(source, wide, high);
                double Inset(string name, double otherwise) => body?.Attribute(name) is { } inset ? DrawingBox.Points(inset.Value) : otherwise;
                var room = (string?)body?.Attribute("vert") is null or "horz" ? wide - left - right - Inset("lIns", 7.2) - Inset("rIns", 7.2) : high - top - bottom - Inset("tIns", 3.6) - Inset("bIns", 3.6);
                if (OdfUnits.Whole((string?)body?.Attribute("numCol")) is > 1 and var columns)
                    room = (room - (columns - 1) * Inset("spcCol", 0)) / columns;
                var flow = new Flow(writer, Part, FlowKind.Box, room, this)
                {
                    Settles = !writer.marking && (string?)body?.Attribute("anchor") is "ctr" or "b" && (string?)body?.Attribute("vert") is null or "horz",
                };
                // Black is what letters without a color are anyway.
                var outside = writer.ink;
                writer.ink = writer.drawings.Colors.ResolveChild(source.Element(Drawings.Wps + "style")?.Element(Ns.A + "fontRef")) is { } color && color.R + color.G + color.B > 0.01 ? color : null;
                if (content != null)
                    flow.Walk(content.Elements());
                flow.Finish();
                writer.ink = outside;
                var measure = new Lazy<(double Below, OdfShapeWriter.Fitting Fit)>(() => content != null ? Measure(source, content, body, wide, high, flow.Settles) : default);
                if (flow.Settles && (int)Math.Round(measure.Value.Below * 20) is > 0 and var rest)
                {
                    said.Elements().First().SetAttributeValue("bIns", OdfUnits.Emu(Inset("bIns", 3.6) + rest / 20.0));
                    said.Elements().First().SetAttributeValue(Wml.Own + "after", rest);
                }
                said.Add(new XElement(Ns.A + "p"));
                one.Add(said);
                one.AddAnnotation(new OdfShapeWriter.Told([.. flow.Root.Elements()], (left, top, right, bottom), Inset("lIns", 7.2) + Inset("rIns", 7.2) - Inset("tIns", 3.6) - Inset("bIns", 3.6), Drawings.Standing(source).FlipV,
                    new(() => writer.marking ? new(0, 0, Cut: true) : measure.Value.Fit)));
            }
        }

        /// <summary>
        /// What Word makes of the words of a box, by our own layout. The room below the last letters, in points: what the last line is higher than they are and what its
        /// paragraph has below it. Word counts it as far as the box has room for it, and has longer texts begin at the top; LibreOffice does not count it (measured with
        /// both). And how the lines fit where the words are a drawing's: those that show at least half in Word are to show in LibreOffice, whose letters stand at the bottom
        /// of their lines and which knows no room above the first (measured with every kind of spacing at every anchor).
        /// </summary>
        /// <param name="settles">Whether the room below the last letters is said as the box's own.</param>
        (double Below, OdfShapeWriter.Fitting Fit) Measure(XElement source, XElement content, XElement? body, double wide, double high, bool settles)
        {
            var (left, top, right, bottom) = TextBoxLayout.Insets(body, source, wide, high, writer.context.Theme);
            var (across, down) = TextBoxLayout.Vertical(body) ? (high - top - bottom, wide - left - right) : (wide - left - right, high - top - bottom);
            var pitch = Kind is FlowKind.Body or FlowKind.Cell && writer.SectionAt is { } section ? Paginator.GridPitch(section) : null;
            var (lines, _, _, height) = writer.Tables.Blocks(writer.Measured.Box(content), Math.Max(1, across), new TextSettings { LinePitch = pitch }, new PageFields(1, "decimal", 0, 0));
            if (lines.Count == 0)
                return default;
            var letters = lines.Max(l => l.Top + l.Line.FitHeight);
            var grows = body != null && TextBoxLayout.Grows(body);
            var below = content.Elements().LastOrDefault()?.Name == W + "tbl" ? 0 : grows ? height - letters : Math.Clamp(down - letters, 0, height - letters);
            if (OdfUnits.Whole((string?)body?.Attribute("numCol")) is > 1)
                return (below, new(0, 0, Cut: true));
            var (end, shown) = (lines.Max(l => l.Top + l.Line.Height), lines.Where(l => l.Top + l.Line.Height / 2 < down).ToList());
            var more = !grows && shown.Count > 0 ? Math.Max(0, shown.Max(l => l.Top + l.Line.Height) - down) : 0;
            var first = lines.MinBy(l => l.Top)!;
            double Stands(double free) => (string?)body?.Attribute("anchor") switch { "ctr" => Math.Max(0, free) / 2, "b" => Math.Max(0, free), _ => 0 };
            var lower = pitch is > 0 || first.Nest > 0 ? 0 : Stands(down + more - (settles ? below : 0) - end + first.Top) + first.Line.Height - first.Line.Below - first.Line.LoweredBelow
                - Stands(down - height) - first.Top - first.Line.Baseline;
            return (below, new(more, lower, shown.Count < lines.Count));
        }

        /// <summary>Words that bend along a path: they are those of a slide, which alone can.</summary>
        IEnumerable<XElement> Bent(XElement content)
        {
            foreach (var p in content.Descendants(W + "p"))
            {
                var look = LookOf(p, first: false, numbers: false);
                var made = new XElement(Ns.A + "p", new XElement(Ns.A + "pPr", new XAttribute("algn", look.Format.Justification switch { "center" => "ctr", "right" or "end" => "r", "both" or "distribute" => "just", _ => "l" })));
                foreach (var r in p.Descendants(W + "r"))
                {
                    var (format, _) = writer.LooksOf(look.StyleId, r.Child("rPr"), tableRun);
                    var text = string.Concat(r.Elements(W + "t").Select(ModelReader.Text));
                    if (text.Length == 0 || format.Vanish == true)
                        continue;
                    XElement? Face(string name, WordSlot slot) => writer.fonts.Family(format, slot) is { Length: > 0 } family ? new XElement(Ns.A + name, new XAttribute("typeface", family)) : null;
                    made.Add(new XElement(Ns.A + "r", new XElement(Ns.A + "rPr", new XAttribute("sz", (int)Math.Round((format.Size ?? 10) * 100)), new XAttribute("b", format.Bold == true ? 1 : 0), new XAttribute("i", format.Italic == true ? 1 : 0),
                        TextEffects.Outline(format), TextEffects.Fill(format) ?? new XElement(Ns.A + "solidFill", new XElement(Ns.A + "srgbClr", new XAttribute("val", writer.Plain(format) is { } color ? color.ToHex().TrimStart('#') : "000000"))),
                        TextEffects.EffectList(format), Face("latin", WordSlot.Ascii), Face("ea", WordSlot.EastAsia), Face("cs", WordSlot.ComplexScript)), new XElement(Ns.A + "t", text)));
                }
                yield return made;
            }
        }

        // Paragraphs in frames.

        /// <summary>The paragraphs of a frame while they are gathered, and where it stands.</summary>
        (XElement Place, List<XElement> Paragraphs)? framed;

        /// <summary>The large letters the next paragraph begins with, and what their frame says.</summary>
        (XElement Paragraph, XElement Place)? capital;

        /// <summary>The frame a paragraph stands in, its own word over its style's.</summary>
        XElement? PlaceOf(XElement p) => p.Child("pPr").Child("framePr") != null || p.Child("pPr").Child("pStyle").Val() is { } id && styles.Find(id) != null
            ? styles.Paragraph(p.Child("pPr").Child("pStyle").Val(), Direct(p)).Frame : null;

        static bool Same(XElement a, XElement b) => a.Attributes().Count() == b.Attributes().Count() && a.Attributes().All(x => (string?)b.Attribute(x.Name) == x.Value);

        /// <summary>Whether a paragraph stands in a frame: it waits there for those that stand in it too, and a large first letter for its paragraph.</summary>
        bool Framed(XElement p)
        {
            if (Kind is not (FlowKind.Body or FlowKind.Header) || p.Child("pPr").Child("sectPr") != null || PlaceOf(p) is not { } place)
                return false;
            if (place.Attr("dropCap") == "drop" && place.Number("lines") is >= 2 and <= 10 && string.Concat(p.Descendants(W + "t").Select(t => t.Value)).Length is > 0 and < 32
                && !p.Descendants().Any(e => e.Name.LocalName is "drawing" or "pict" or "object" or "br" or "tab" or "fldChar"))
            {
                EndFrame();
                LoneCapital();
                capital = (p, place);
                return true;
            }
            if (framed is var (known, paragraphs) && Same(known, place))
            {
                paragraphs.Add(p);
                return true;
            }
            EndFrame();
            framed = (place, [p]);
            return true;
        }

        /// <summary>A large letter no paragraph follows is one by itself.</summary>
        void LoneCapital()
        {
            if (capital is not var (p, _))
                return;
            capital = null;
            Write(p);
        }

        /// <summary>The letters a paragraph begins with that are as high as several of its lines.</summary>
        void Dropped(XElement p, Line line)
        {
            foreach (var r in p.Descendants(W + "r"))
            {
                // Their size and place come from the lines they are as high as.
                var run = new XElement(r);
                run.Child("rPr")?.Elements().Where(e => e.Name.LocalName is "sz" or "szCs" or "position").Remove();
                Run(run, line);
            }
        }

        XElement? CapitalOf(XElement p, XElement place, Line line)
        {
            var lines = styles.Paragraph(p.Child("pPr").Child("pStyle").Val(), Direct(p));
            var letters = writer.LooksOf(StyleOf(p), p.Descendants(W + "r").FirstOrDefault(r => r.Child("t") != null).Child("rPr"), tableRun).Format;
            return new(Style("drop-cap"), new XAttribute(Style("lines"), (int)Math.Round(place.Number("lines") ?? 2)),
                new XAttribute(Style("length"), Math.Max(1, string.Concat(p.Descendants(W + "t").Select(t => t.Value)).Length)), new XAttribute(Style("distance"), Points(place.Twips("hSpace") ?? 0)),
                // How large they are and where they stand other programs work out themselves; this engine keeps what Word was told.
                lines.LineRule == "exact" && lines.Line is { } high ? (object[])[new XAttribute(W + "line", (int)Math.Round(high)), new XAttribute(W + "sz", (int)Math.Round((letters.Size ?? 10) * 2)), new XAttribute(W + "position", (int)Math.Round((letters.Position ?? 0) * 2))] : null);
        }

        /// <summary>Puts the frame whose paragraphs have been gathered beside the paragraph that comes next.</summary>
        void EndFrame()
        {
            if (framed is not var (place, paragraphs))
                return;
            framed = null;
            if (Kind == FlowKind.Body && breaks == null && master == null && styles.Paragraph(paragraphs[0].Child("pPr").Child("pStyle").Val(), Direct(paragraphs[0])).PageBreakBefore == true)
                breaks = "page";
            double Twips(string name) => place.Twips(name) ?? 0;
            var (wide, high, exact) = (Twips("w"), Twips("h"), place.Attr("hRule") == "exact");
            var looks = paragraphs.ConvertAll(p => styles.Paragraph(p.Child("pPr").Child("pStyle").Val(), Direct(p)));
            var direction = looks[0].TextDirection;
            var turned = high > 0 && direction is "tbRl" or "tbRlV" or "btLr";
            // Lines alone in a frame without a width make it as wide as they are.
            var slim = wide <= 0 && paragraphs.Count == 1;
            var width = wide > 0 ? wide : Width;
            // Lines round all its paragraphs Word draws round the whole frame, down to its height, and the text beside keeps its distance from them: they are
            // the frame's own then. They stand a little further off its letters than those of paragraphs in the text (see Paginator.PlaceFrame).
            var lines = turned || place.Attr("dropCap") is "drop" or "margin" || slim && place.Attr("x") == null && place.Attr("xAlign") is "right" or "outside" ? null : writer.Around(looks);
            BorderLine? Line(string side) => lines?.GetValueOrDefault(side);
            double Off(string side) => Line(side) is { } line ? line.Space + (side switch { "left" => 1.4, "right" => 1.55, _ => 0 }) : 0;
            var (outerLeft, outerRight) = (Off("left") + (Line("left")?.Total ?? 0), Off("right") + (Line("right")?.Total ?? 0));
            var inner = new Flow(writer, Part, FlowKind.Frame, turned ? high : width, this) { Unlined = lines != null };
            foreach (var p in paragraphs)
                inner.Paragraph(p);
            inner.Finish();

            var section = writer.SectionAt ?? writer.Sections[^1];
            var (across, free) = place.Attr("hAnchor") switch { "page" => ("page", section.PageWidth), "margin" => ("page-content", writer.TextOf(section).Width), _ => ("paragraph", Width) };
            var (left, right, above) = (Twips("hSpace"), Twips("hSpace"), Twips("vSpace"));
            var below = above;
            string horizontal = "from-left", vertical = "from-top";
            var x = Twips("x");
            if (place.Attr("dropCap") is ("drop" or "margin") and var capital)
                (across, x) = ("paragraph", capital == "drop" ? 0 : -width - left);
            else if (place.Attr("x") == null && place.Attr("xAlign") is { } side)
            {
                // Where its width is known the place is a number, and the room beside it stays.
                var aligned = side is "right" or "outside" ? 1.0 : side == "center" ? 0.5 : 0;
                if (!slim || aligned == 0)
                    x = (free - width) * aligned;
                else if (aligned == 1)
                    (horizontal, right) = ("right", 0);
                else
                    horizontal = "center";
            }
            (x, width) = (x - outerLeft, width + outerLeft + outerRight);
            var anchor = VerticalAnchor(place, "vAnchor", "y", "yAlign");
            var down = anchor switch { "page" => "page", "margin" => "page-content", _ => "paragraph-content" };
            leaning |= anchor == "text";
            if (anchor != "text" && place.Attr("y") == null && place.Attr("yAlign") is ("bottom" or "outside" or "center") and var stand)
                (vertical, below) = stand == "center" ? ("middle", below) : ("bottom", 0);
            var properties = new XElement(Style("graphic-properties"), lines == null ? Bare() : Bare().Where(a => a.Name.LocalName is not ("border" or "padding" or "stroke")).Concat(Edges(Line, "", padding: Off)),
                Room(left, above, right, below), new XAttribute(Style("horizontal-pos"), horizontal), new XAttribute(Style("horizontal-rel"), across),
                new XAttribute(Style("vertical-pos"), vertical), new XAttribute(Style("vertical-rel"), down), new XAttribute(Style("wrap"), place.Attr("wrap") switch { "notBeside" => "none", "none" => "run-through", _ => slim || horizontal != "from-left" ? "parallel" : Sides(across == "page" ? x - writer.TextOf(section).Left : x, width, left, right) }),
                new XAttribute(Style("run-through"), "foreground"), new XAttribute(Style("flow-with-text"), "false"), !turned ? null : direction == "btLr" ? new[] { new XAttribute(Loext("writing-mode"), "bt-lr") }
                    : [new(Style("writing-mode"), "tb-rl"), new(Loext("writing-mode"), "tb-rl90")]);
            // That it is a frame of paragraphs and no box of its own stands there in Word's words, for this engine's own reading.
            var frame = Kept(place);
            beside.Add(writer.Hand(place, new XElement(Draw("frame"), frame, lines == null ? null : Kept(lines), direction != null ? new XAttribute(W + "textDirection", direction) : null, new XAttribute(Draw("style-name"), output.Styles.Style("graphic", OdfShapeWriter.Real, properties)), new XAttribute(Draw("name"), writer.FrameName(null, "Frame")), new XAttribute(Text("anchor-type"), "paragraph"),
                new XAttribute(Svg("x"), Points(x)), new XAttribute(Svg("y"), Points(Twips("y"))), slim ? null : new XAttribute(Svg("width"), Points(width)), exact && high > 0 ? new XAttribute(Svg("height"), Points(high)) : null,
                new XElement(Draw("text-box"), exact && high > 0 ? null : new XAttribute(Fo("min-height"), Points(Math.Max(1, high))), slim ? new XAttribute(Fo("min-width"), "1pt") : null, inner.Root.Nodes())), new XElement(W + "all", paragraphs)));
        }

        /// <summary>Lines of paragraphs in Word's words, for this engine's own reading.</summary>
        public static XAttribute Kept(Dictionary<string, BorderLine> lines) => new(W + "pBdr", string.Join(' ', lines.Select(side => string.Create(CultureInfo.InvariantCulture,
            $"{side.Key}={side.Value.Style},{Math.Round(side.Value.Width * 8)},{Math.Round(side.Value.Space)},{(side.Value.AutoColor ? "auto" : side.Value.Color.ToHex().TrimStart('#').ToUpperInvariant())}"))));

        /// <summary>What Word says of the place of a frame or table, as one attribute of its name.</summary>
        static XAttribute Kept(XElement place) =>
            new(place.Name, string.Join(' ', place.Attributes().Where(a => a.Name.Namespace == W && !a.Value.Any(char.IsWhiteSpace)).Select(a => a.Name.LocalName + "=" + a.Value)));

        /// <summary>On which sides of a frame text stands: before its version of 2013 Word puts none where less than an inch is left for it, other programs do.</summary>
        /// <param name="x">Where the frame stands in the width of the text.</param>
        /// <param name="left">How far the text keeps from it on the left.</param>
        /// <param name="right">How far on the right.</param>
        string Sides(double x, double width, double left, double right)
        {
            const double Inch = 72;
            if (!writer.context.Profile.FrameRoomFromInch)
                return "parallel";
            var (before, after) = (x - left > Inch, Width - x - width - right > Inch - 0.1);
            return before ? after ? "parallel" : "left" : after ? "right" : "none";
        }

        /// <summary>What a frame's or a table's place down the page is measured from: "page", "margin" or "text".</summary>
        string VerticalAnchor(XElement place, string anchor, string offset, string align) =>
            writer.context.Profile.UnplacedFramesAtParagraph && (place.Twips(offset) ?? 0) == 0 && (place.Attr(align) is null or "inline" || offset == "y" && place.Attr("y") != null) ? "text" : place.Attr(anchor) ?? "margin";

        /// <summary>A table that stands beside the text, as a frame that holds nothing else and may run on over pages.</summary>
        /// <param name="insets">How far the text of its first and last cells stands within it: in older documents that is what stands at its place.</param>
        XElement FloatingTable(XElement place, XElement table, double width, string number, TableFormat format, (double Left, double Right) insets)
        {
            double Twips(string name) => place.Twips(name) ?? 0;
            var section = writer.SectionAt ?? writer.Sections[^1];
            var older = writer.context.Profile.FloatingTablesByText;
            var (inset, after) = older ? insets : (0, 0);
            var (across, free) = place.Attr("horzAnchor") switch { "page" => ("page", section.PageWidth), "margin" => ("page-content", writer.TextOf(section).Width), _ => ("paragraph", Width) };
            var x = place.Attr("tblpXSpec") switch
            {
                "left" or "inside" => -inset, "right" or "outside" => free - width + after, "center" => (free - width) / 2,
                _ => Twips("tblpX") + (older ? (format.Indent ?? 0) - inset : format.Framed ? format.Indent ?? 0 : 0),
            };
            var anchor = VerticalAnchor(place, "vertAnchor", "tblpY", "tblpYSpec");
            var (above, below) = (Twips("topFromText"), Twips("bottomFromText"));
            var (vertical, y) = ("from-top", Twips("tblpY"));
            switch (place.Attr("tblpYSpec"))
            {
                case "top" or "inside":
                    y = 0;
                    break;
                case "bottom" or "outside" when anchor != "text":
                    (vertical, y, below) = ("bottom", 0, 0);
                    break;
                case "center" when anchor != "text":
                    (vertical, y) = ("middle", 0);
                    break;
            }
            var properties = new XElement(Style("graphic-properties"), Bare(), Room(Twips("leftFromText"), above, Twips("rightFromText"), below), new XAttribute(Style("horizontal-pos"), "from-left"), new XAttribute(Style("horizontal-rel"), across),
                new XAttribute(Style("vertical-pos"), vertical), new XAttribute(Style("vertical-rel"), anchor switch { "page" => "page", "margin" => "page-content", _ => "paragraph" }), new XAttribute(Style("wrap"), "parallel"),
                new XAttribute(Style("run-through"), "foreground"), new XAttribute(Style("flow-with-text"), Kind == FlowKind.Cell ? "true" : "false"), format.NoOverlap ? new XAttribute(Loext("allow-overlap"), "false") : null);
            // Its place in Word's words, for this engine's own reading; what the table is indented by counts there too, which has no word of its own here.
            var kept = new XElement(W + "tblpPr", place.Attributes());
            if ((older || format.Framed) && place.Attr("tblpXSpec") == null && format.Indent is { } indent && Math.Abs(indent) > 0.02)
                kept.SetAttributeValue(W + "tblpX", (int)Math.Round((Twips("tblpX") + indent) * 20));
            return new XElement(Draw("frame"), Kept(kept), new XAttribute(Draw("style-name"), output.Styles.Style("graphic", OdfShapeWriter.Real, properties)), new XAttribute(Draw("name"), writer.FrameName(null, "Table frame " + number)), new XAttribute(Text("anchor-type"), "paragraph"),
                new XAttribute(Svg("x"), Points(x)), new XAttribute(Svg("y"), Points(y)), new XAttribute(Svg("width"), Points(width)), new XAttribute(Loext("may-break-between-pages"), "true"),
                new XElement(Draw("text-box"), new XAttribute(Fo("min-height"), "1pt"), table));
        }

        // Formulas.

        /// <summary>A paragraph of nothing but formulas: they stand in a line of their own, wherever they want to.</summary>
        bool Equation(XElement p, Line line)
        {
            var lone = ModelReader.LoneMath(p);
            var whole = lone.Count > 0 ? new XElement(MathLayout.M + "oMathPara", lone.Select(o => new XElement(o)))
                : p.Elements().Where(e => e.Name != W + "pPr" && e.Name.LocalName is not ("bookmarkStart" or "bookmarkEnd" or "proofErr")).ToList() is [var only] && only.Name == MathLayout.M + "oMathPara" ? only : null;
            if (whole == null || Instructing)
                return false;
            foreach (var mark in p.Elements(W + "bookmarkStart"))
                Mark(mark, line);
            Formula(whole, line, display: true);
            foreach (var mark in p.Elements(W + "bookmarkEnd"))
                Mark(mark, line);
            var side = (string?)whole.Element(MathLayout.M + "oMathParaPr")?.Element(MathLayout.M + "jc")?.Attribute(MathLayout.M + "val")
                ?? (string?)writer.context.Settings?.Element(MathLayout.M + "mathPr")?.Element(MathLayout.M + "defJc")?.Attribute(MathLayout.M + "val");
            line.Aligned = side is "left" or "right" ? side : "center";
            return true;
        }

        /// <summary>A formula in the line, as a document of its own that says what it shows, and a frame as large as it.</summary>
        void Formula(XElement e, Line line, bool display)
        {
            var m = MathLayout.M;
            var maths = e.Name == m + "oMathPara" ? e.Elements(m + "oMath").ToList() : [e];
            if (maths.Count == 0 || Instructing)
                return;
            // Those of one paragraph stand one after the other.
            var math = maths.Count == 1 ? maths[0] : new XElement(m + "oMath", maths.SelectMany(o => o.Elements()));
            var format = styles.Run(line.StyleId, null, null, tableRun);
            var formats = new Dictionary<XElement, RunFormat>();
            foreach (var properties in math.Descendants(W + "rPr"))
                formats[properties] = writer.LooksOf(line.StyleId, properties, tableRun).Format;
            var lines = ParagraphLayout.EquationLines(writer.context, writer.fonts, new MathInline(math, display, null, format, formats), display ? Math.Max(20, Width - (line.Look.Format.Left ?? 0) - (line.Look.Format.Right ?? 0)) : double.MaxValue);
            var first = math.Descendants(m + "r").Select(r => r.Element(W + "rPr")).FirstOrDefault(r => r != null);
            var size = (first != null ? formats[first].Size : null) ?? format.Size ?? 10;
            string? ColorOf(XElement run)
            {
                var letters = run.Element(W + "rPr") is { } own && formats.TryGetValue(own, out var known) ? known : format;
                return writer.Plain(letters) is { } color && color.ToHex().TrimStart('#') is var hex && hex != "000000" ? hex : null;
            }
            var place = output.Formula([math], size, !display, ColorOf);
            var (width, above, below) = lines.Count > 0 ? (lines.Max(l => l.Width), lines[0].Ascent, lines.Sum(l => l.Ascent + l.Descent) - lines[0].Ascent)
                : (Math.Max(size, math.Descendants(m + "t").Sum(t => t.Value.Length) * size * 0.55), size * 0.9, size * 0.3);
            var style = output.Styles.Style("graphic", new XElement(Style("graphic-properties"), Bare(), Room(0, 0, 0, 0), new XAttribute(Style("vertical-pos"), "from-top"), new XAttribute(Style("vertical-rel"), "baseline"),
                new XAttribute(Style("horizontal-pos"), "center"), new XAttribute(Style("horizontal-rel"), "paragraph-content")));
            var letter = format.Clone();
            letter.Size = size;
            var frame = new XElement(Draw("frame"), new XAttribute(Draw("style-name"), style), new XAttribute(Draw("name"), writer.FrameName(null, "Formula")), new XAttribute(Text("anchor-type"), "as-char"),
                new XAttribute(Svg("y"), Points(-above)), new XAttribute(Svg("width"), Points(Math.Max(1, width))), new XAttribute(Svg("height"), Points(Math.Max(1, above + below))), new XElement(Draw("object"), OdfOutput.Link(place)));
            line.Put(line.SpanOf(writer.Letters(letter), null), writer.Hand(e.Attribute(OdfMarks.Number) != null ? e : maths[0], frame, e));
        }
    }
}
