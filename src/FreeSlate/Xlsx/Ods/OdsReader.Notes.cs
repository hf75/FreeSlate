using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Odf;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Ods;

// Annotations of cells as the notes of a workbook: the comments part with their authors and texts, and the shapes of
// their boxes in a drawing of the older kind (VML), as Excel writes them.
sealed partial class OdsReader
{
    int noteParts;

    /// <summary>The parts of the notes' boxes, with where the file puts each box and how large, in points; null where it does not say.</summary>
    readonly Dictionary<OdsSheet, (string Part, List<(double X, double Y, double Width, double Height)?> Boxes)> boxes = [];

    /// <summary>Puts the boxes of a sheet's notes where the file has them: anchored to the cells they lie over, in pixels.</summary>
    void Boxes(OdsSheet from, Worksheet sheet)
    {
        if (!boxes.TryGetValue(from, out var placed))
            return;
        if (placed.Boxes.Exists(b => b != null))
            Place(sheet, "/" + placed.Part, placed.Boxes);
        if (sheet.Workbook.Said is { } said && shownNotes.TryGetValue(from, out var shown))
            Shown(sheet, said, shown, "/" + placed.Part);
    }

    static void Place(Worksheet sheet, string part, List<(double X, double Y, double Width, double Height)?> boxes)
    {
        var geometry = new Editing.DrawingEdits.Geometry(sheet);
        var next = 0;
        var markup = AnchorMarkup().Replace(Encoding.UTF8.GetString(sheet.Workbook.Package.ReadBytes(part)), anchor =>
        {
            if (next >= boxes.Count || boxes[next++] is not var (x, y, width, height))
                return anchor.Value;
            // A box begins with a pixel and is so many of them wide and high wherever it begins.
            static long Pixels(long emu) => (emu + 4762) / 9525;
            static long Emu(double points) => (long)Math.Round(Math.Max(0, points) / 0.75, MidpointRounding.AwayFromZero) * 9525;
            var (from, to) = (geometry.Marker(Emu(x), Emu(y)), geometry.Marker(Emu(x) + Emu(width), Emu(y) + Emu(height)));
            return "<x:Anchor>" + string.Join(", ", new[] { from.Column, Pixels(from.ColumnOffset), from.Row, Pixels(from.RowOffset), to.Column, Pixels(to.ColumnOffset), to.Row, Pixels(to.RowOffset) }
                .Select(v => v.ToString(CultureInfo.InvariantCulture))) + "</x:Anchor>";
        });
        sheet.Workbook.Package.Replace(part, Encoding.UTF8.GetBytes(markup));
    }

    /// <summary>The notes the sheets show in a file of another program, with their cells.</summary>
    readonly Dictionary<OdsSheet, Dictionary<CellRef, XElement>> shownNotes = [];

    /// <summary>Keeps how the notes a sheet shows look in the program that wrote the file: its pages show them so.</summary>
    void Shown(Worksheet sheet, Printing.SaidSizes said, Dictionary<CellRef, XElement> shown, string part)
    {
        var columns = new Printing.SaidLines(c => sheet.ColumnPixels(c) is > 0 and var pixels ? said.WidthOf(sheet, c, pixels) : 0);
        var rows = new Printing.SaidLines(r => sheet.IsRowHidden(r) ? 0 : said.Told(sheet, r, OwnHeight(sheet, r)));
        foreach (var note in Editing.CommentEdits.Notes(sheet, new RangeRef(0, 0, Grid.Rows - 1, Grid.Columns - 1)))
        {
            if (!shown.TryGetValue(note.Cell, out var annotation) || NoteShapes(sheet, annotation, part) is not var (box, shade, line, leaves))
                continue;
            double? Length(string name) => OdsUnits.Points((string?)annotation.Attribute(OdsNs.XSvg + name));
            const double Millimetre = 72 / 25.4, Hundredth = 72 / 2540.0;
            var range = sheet.MergedAt(note.Cell.Row, note.Cell.Column) ?? new RangeRef(note.Cell);
            // One without a place stands 6 millimeters right of its cell and 15 above it, 29 by 18 large or as high as its text (measured with LibreOffice 26.8).
            var (left, top, width, height) = (Length("x"), Length("y")) is ({ } x, { } y)
                ? (x - columns.Edge(range.LastColumn + 1) * Hundredth, y - rows.Edge(range.Row) * Hundredth, Length("width") ?? 29 * Millimetre, Length("height") ?? 18 * Millimetre)
                : (6 * Millimetre, -15 * Millimetre, 29 * Millimetre, box.Descendants(Ns.A + "spAutoFit").Any() ? 0 : 18 * Millimetre);
            said.Notes[(sheet, Painting.SheetNotes.State(note))] = new(box, shade, line, left, top, width, height, leaves) { Place = (Length("x"), Length("y")) is ({ } across, { } down) ? (across, down) : null };
        }
    }

    /// <summary>A note's box as a shape, its shadow, the line to its cell, which begins at the box, and how that leaves it; null for a note that cannot be drawn so.</summary>
    (XElement Box, Printing.NoteShade? Shade, XElement? Line, OdfCaption Leaves)? NoteShapes(Worksheet sheet, XElement annotation, string part)
    {
        var name = Styled((string?)annotation.Attribute(OdsNs.XDraw + "style-name"), sheet.Workbook);
        XElement? Made(XElement element) => Shapes(sheet.Workbook).Loose(Drawn, [element]).FirstOrDefault().Shape;
        var frame = new XElement(OdfNs.Draw + "frame", new XAttribute(OdfNs.Draw + "style-name", name.Box), Lengths(("width", (string?)annotation.Attribute(OdsNs.XSvg + "width") ?? "29mm"), ("height", (string?)annotation.Attribute(OdsNs.XSvg + "height") ?? "18mm")),
            new XElement(OdfNs.Draw + "text-box", annotation.Attribute(OdfNs.Draw + "corner-radius"), annotation.Elements().Where(e => e.Name.Namespace == OdfNs.Text)));
        if (Made(frame) is not { } box)
            return null;
        // Its ends are those of a line of the same look, turned round.
        var line = Made(new XElement(OdfNs.Draw + "line", new XAttribute(OdfNs.Draw + "style-name", name.Line), Lengths(("x1", "0mm"), ("y1", "0mm"), ("x2", "50mm"), ("y2", "0mm"))))?.Descendants(Ns.A + "ln").FirstOrDefault();
        foreach (var element in box.DescendantsAndSelf().Where(e => e.Name.Namespace == P).ToList())
            element.Name = Xdr + element.Name.LocalName;
        foreach (var named in box.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == Ns.R).ToList())
        {
            if (made.Related(Drawn).FirstOrDefault(r => r.Id == named.Value) is { Id: not null, External: false } related)
                named.Value = SheetParts.Relate(sheet.Workbook.Package, part, Taken(sheet.Workbook.Package, related.Target), related.Type);
        }
        var shade = name.Shade != null ? name.Shade with { Radius = OdsUnits.Points((string?)annotation.Attribute(OdfNs.Draw + "corner-radius")) ?? 0 } : null;
        // Of a hatched box without a ground only the lines cast one (measured).
        if (shade != null && box.Descendants(Ns.A + "pattFill").FirstOrDefault() is { } hatch && hatch.Element(Ns.A + "bgClr") is { } ground && ground.Descendants(Ns.A + "alpha").Any(a => (string?)a.Attribute("val") == "0"))
            shade = shade with { Fill = new XElement(hatch.Name, hatch.Attributes(), new XElement(Ns.A + "fgClr", shade.Fill.Elements()), ground) };
        return (box, shade, line?.Element(Ns.A + "noFill") != null ? null : line, name.Leaves);

        static IEnumerable<XAttribute> Lengths(params (string Name, string Value)[] lengths) => lengths.Select(l => new XAttribute(OdfNs.Svg + l.Name, l.Value));
    }

    readonly Dictionary<string, (string Box, Printing.NoteShade? Shade, string Line, OdfCaption Leaves)> noteStyles = new(StringComparer.Ordinal);

    /// <summary>
    /// The styles of a note's box and of its line as shapes have them, and its shadow, which only the box casts, without its text: everything its own says over what stands behind it, but for whether
    /// there is a shadow and for the letters, of which LibreOffice takes only what that says (measured with 26.8).
    /// </summary>
    (string Box, Printing.NoteShade? Shade, string Line, OdfCaption Leaves) Styled(string? name, Workbook book)
    {
        if (noteStyles.TryGetValue(name ?? "", out var known))
            return known;
        Shapes(book);
        var style = styles.Find(name, "graphic");
        var look = NoteBox(style);
        // What does not count there: its lines are broken whatever is said, and it is no wider than said and no higher than its text needs.
        foreach (var idle in (ReadOnlySpan<string>)["fo:wrap-option", "draw:auto-grow-width", "fo:min-height"])
            look.Remove(idle);
        shapeStyles!.Include(NoteArrow);
        var shade = look.GetValueOrDefault("draw:shadow") != "visible" ? null
            : new Printing.NoteShade(new XElement(Ns.A + "solidFill", new XElement(Ns.A + "srgbClr", new XAttribute("val", OdfUnits.Color(look.GetValueOrDefault("draw:shadow-color")) ?? "000000"),
                OdfUnits.Percent(look.GetValueOrDefault("draw:shadow-opacity")) is < 1 and var opacity ? new XElement(Ns.A + "alpha", new XAttribute("val", (int)Math.Round(Math.Max(0, opacity) * 100000))) : null)),
                OdsUnits.Points(look.GetValueOrDefault("draw:shadow-offset-x")) ?? 0, OdsUnits.Points(look.GetValueOrDefault("draw:shadow-offset-y")) ?? 0, 0);
        look.Remove("draw:shadow");
        var number = noteStyles.Count.ToString(CultureInfo.InvariantCulture);
        var (box, line) = (Add("box", look, true), Add("line", look, false));
        return noteStyles[name ?? ""] = (box, shade, line, OdfCaption.Of(property => look.GetValueOrDefault("draw:" + property)));

        string Add(string kind, Dictionary<string, string> look, bool letters)
        {
            static IEnumerable<XAttribute> Said(Dictionary<string, string> said) => said.Select(p => (Name: p.Key.Split(':'), p.Value)).Where(p => p.Name.Length == 2)
                .Select(p => (Space: OdfNs.Usual.FirstOrDefault(u => u.Prefix == p.Name[0]).Name, p.Name, p.Value)).Where(p => p.Space != null).Select(p => new XAttribute(p.Space + p.Name[1], p.Value));
            // The line of a caption begins at its tip, but here at the box.
            if (kind == "line")
                look = look.ToDictionary(p => p.Key.StartsWith("draw:marker-start", StringComparison.Ordinal) ? p.Key.Replace("start", "end", StringComparison.Ordinal)
                    : p.Key.StartsWith("draw:marker-end", StringComparison.Ordinal) ? p.Key.Replace("end", "start", StringComparison.Ordinal) : p.Key, p => p.Value, StringComparer.Ordinal);
            var called = $"note {kind} {number}";
            var element = new XElement(OdfNs.Style + "style", new XAttribute(OdfNs.Style + "name", called), new XAttribute(OdfNs.Style + "family", "graphic"), new XElement(OdfNs.Style + "graphic-properties", Said(look)),
                letters ? new XElement(OdfNs.Style + "paragraph-properties", Said(Behind(style, "paragraph", []))) : null, letters ? new XElement(OdfNs.Style + "text-properties", Said(Behind(style, "text", UsualLetters))) : null);
            shapeStyles!.Include(new OdfStyle(called, "graphic", element, automatic: false, master: false));
            return called;
        }
    }

    /// <summary>What is said of a note's box: by its own style over what stands behind it, which alone says whether it has a shadow in LibreOffice (measured with 26.8).</summary>
    Dictionary<string, string> NoteBox(OdsStyle? style)
    {
        var look = Behind(style, "graphic", UsualBox);
        if (style?.Properties.TryGetValue("graphic", out var own) == true)
            OdsStyles.Lay(look, ByExcel || Ours ? own : own.Where(p => p.Key != "draw:shadow").ToDictionary(p => p.Key, p => p.Value, StringComparer.Ordinal));
        return look;
    }

    [System.Text.RegularExpressions.GeneratedRegex("<x:Anchor>[^<]*</x:Anchor>")]
    private static partial System.Text.RegularExpressions.Regex AnchorMarkup();

    /// <summary>Writes a sheet's notes and gives the relationships of its comments and its drawing.</summary>
    (string Comments, string Drawing) Notes(OdsSheet sheet, List<(int Row, int Column, OdsCell Cell)> notes, List<(string Id, string Type, string Target, bool External)> relationships)
    {
        var placed = new List<(double X, double Y, double Width, double Height)?>();
        var number = ++noteParts;
        var authors = new List<string>();
        var comments = new StringBuilder();
        var shapes = new StringBuilder();
        var shapeId = 1024 * number;
        foreach (var (row, column, cell) in notes)
        {
            var annotation = cell.Annotation!;
            var author = annotation.Element(OdsNs.XDc + "creator")?.Value ?? "";
            var authorId = authors.IndexOf(author);
            if (authorId < 0)
            {
                authors.Add(author);
                authorId = authors.Count - 1;
            }
            var reference = CellRef.ColumnName(column) + (row + 1).ToString(CultureInfo.InvariantCulture);
            comments.Append("<comment ref=\"").Append(reference).Append("\" authorId=\"").Append(authorId.ToString(CultureInfo.InvariantCulture)).Append("\"><text>")
                .Append(Words(annotation)).Append("</text></comment>");
            var (box, fields) = Look(annotation);
            var shown = (string?)annotation.Attribute(OdsNs.XOffice + "display") == "true";
            if (shown && styles.ByOthers)
            {
                if (!shownNotes.TryGetValue(sheet, out var known))
                    shownNotes[sheet] = known = [];
                known[new CellRef(row, column)] = annotation;
            }
            var anchor = Anchor(row, column);
            double? Length(string name) => OdsUnits.Points((string?)annotation.Attribute(OdsNs.XSvg + name));
            placed.Add(Length("x") is { } x && Length("y") is { } y && Length("width") is > 0 and { } width && Length("height") is > 0 and { } height ? (x, y, width, height) : null);
            shapes.Append("<v:shape id=\"_x0000_s").Append((++shapeId).ToString(CultureInfo.InvariantCulture))
                .Append("\" type=\"#_x0000_t202\" style='position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:")
                .Append((shapeId - 1024 * number).ToString(CultureInfo.InvariantCulture)).Append(";visibility:").Append(shown ? "visible" : "hidden")
                .Append("' ").Append(box)
                .Append("<x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>").Append(anchor).Append("</x:Anchor><x:AutoFill>False</x:AutoFill>").Append(fields)
                .Append("<x:Row>").Append(row.ToString(CultureInfo.InvariantCulture)).Append("</x:Row><x:Column>").Append(column.ToString(CultureInfo.InvariantCulture)).Append("</x:Column>");
            if (shown)
                shapes.Append("<x:Visible/>");
            shapes.Append("</x:ClientData></v:shape>");
        }
        var part = new StringBuilder(XmlOut.Declaration).Append($"<comments xmlns=\"{Main}\"><authors>");
        foreach (var author in authors)
            part.Append("<author>").Append(XlsxStrings.Escape(author)).Append("</author>");
        part.Append("</authors><commentList>").Append(comments).Append("</commentList></comments>");
        var commentsName = $"xl/comments{number}.xml";
        parts.Add((commentsName, Encoding.UTF8.GetBytes(part.ToString())));
        overrides.Add(("/" + commentsName, "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"));
        var drawing = new StringBuilder("<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">")
            .Append("<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"").Append(number.ToString(CultureInfo.InvariantCulture)).Append("\"/></o:shapelayout>")
            .Append("<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"><v:stroke joinstyle=\"miter\"/>")
            .Append("<v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>").Append(shapes).Append("</xml>");
        var drawingName = $"xl/drawings/vmlDrawing{number}.vml";
        parts.Add((drawingName, Encoding.UTF8.GetBytes(drawing.ToString())));
        boxes[sheet] = (drawingName, placed);
        var drawingId = "rId" + (relationships.Count + 1).ToString(CultureInfo.InvariantCulture);
        relationships.Add((drawingId, RelationshipsNs + "/vmlDrawing", $"../drawings/vmlDrawing{number}.vml", false));
        var commentsId = "rId" + (relationships.Count + 1).ToString(CultureInfo.InvariantCulture);
        relationships.Add((commentsId, RelationshipsNs + "/comments", $"../comments{number}.xml", false));
        return (commentsId, drawingId);
    }

    /// <summary>The style LibreOffice lays its notes by, which stands behind the style of a note's box that is built on no other (measured).</summary>
    const string NoteStyle = "Note";

    /// <summary>What that style says of the box where the file does not have it; the line has the color of the file's lines (all measured).</summary>
    static readonly Dictionary<string, string> UsualBox = new(StringComparer.Ordinal)
    {
        ["draw:stroke"] = "solid", ["draw:fill"] = "solid", ["draw:fill-color"] = "#ffffc0", ["draw:shadow"] = "visible", ["draw:shadow-offset-x"] = "0.1cm", ["draw:shadow-offset-y"] = "0.1cm", ["draw:shadow-color"] = "#000000",
        ["draw:marker-start"] = "note arrow", ["draw:marker-start-width"] = "0.2cm",
        ["fo:padding-left"] = "0.1cm", ["fo:padding-top"] = "0.1cm", ["fo:padding-right"] = "0.1cm", ["fo:padding-bottom"] = "0.1cm",
    };

    /// <summary>The head its line has: as wide as two thirds of its length.</summary>
    static readonly XElement NoteArrow = new(OdfNs.Draw + "marker", new XAttribute(OdfNs.Draw + "name", "note arrow"), new XAttribute(OdfNs.Svg + "viewBox", "0 0 2 3"), new XAttribute(OdfNs.Svg + "d", "M1 0L0 3L2 3Z"));

    /// <summary>And of its letters.</summary>
    static readonly Dictionary<string, string> UsualLetters = new(StringComparer.Ordinal) { ["style:font-name"] = "Liberation Sans", ["style:font-family-generic"] = "swiss", ["fo:font-size"] = "10pt" };

    /// <summary>What stands behind a note's box: the common style it is built on, or that of notes.</summary>
    Dictionary<string, string> Behind(OdsStyle? style, string kind, Dictionary<string, string> usual)
    {
        if (style?.Parent is { } parent && parent != NoteStyle && styles.Named(parent, "graphic") is { } other)
            return styles.Resolved(other, kind);
        var own = styles.Named(NoteStyle, "graphic");
        var result = new Dictionary<string, string>(styles.Resolved(own ?? new OdsStyle("", "graphic"), kind), StringComparer.Ordinal);
        if (own == null)
            OdsStyles.Lay(result, usual);
        return result;
    }

    /// <summary>
    /// How a note's box looks, as the attributes of its shape and what stands in it up to the client's data, and what that says of its text. A file of Excel's says nothing of it but the line all
    /// notes have: it is one Excel makes then.
    /// </summary>
    (string Box, string Fields) Look(XElement annotation)
    {
        var name = (string?)annotation.Attribute(OdsNs.XDraw + "style-name");
        if (ByExcel || Ours && name == null)
            return (Editing.CommentEdits.NewBox, "");
        var style = styles.Find(name, "graphic");
        var look = NoteBox(style);
        string? Said(string property) => look.GetValueOrDefault(property);
        static string Number(double value) => value.ToString("0.####", CultureInfo.InvariantCulture);
        double Points(string property, double otherwise) => OdsUnits.Points(Said(property)) is { } points ? Math.Clamp(points, -1584, 1584) : otherwise;
        string Color(string property, string otherwise) => "#" + (OdsCellFormats.Color(Said(property)) is { Length: >= 6 } argb ? argb[^6..] : otherwise);
        var box = new StringBuilder();
        var inner = new StringBuilder();
        var filled = Said("draw:fill") is not "none";
        box.Append(filled ? $"fillcolor=\"{Color("draw:fill-color", "ffffc0")}\"" : "filled=\"f\"");
        inner.Append(filled ? $"<v:fill color2=\"{Color("draw:fill-color", "ffffc0")}\"" : "<v:fill on=\"f\"");
        if (filled && OdfUnits.Percent(Said("draw:opacity")) is { } opacity and < 0.9995)
            inner.Append(CultureInfo.InvariantCulture, $" opacity=\"{Math.Clamp(opacity, 0, 1):0.####}\"");
        inner.Append("/>");
        if (Said("draw:stroke") is "none")
            box.Append(" stroked=\"f\"");
        else
        {
            // A hair line is a pixel wide.
            var width = Points("svg:stroke-width", 0) is > 0 and var wide ? wide : 0.75;
            box.Append(CultureInfo.InvariantCulture, $" strokecolor=\"{Color("svg:stroke-color", "3465a4")}\" strokeweight=\"{Number(width)}pt\"");
            if (Said("draw:stroke") == "dash" && Dashed(Said("draw:stroke-dash"), width) is { } dashes)
                inner.Append("<v:stroke dashstyle=\"").Append(dashes).Append("\"/>");
        }
        inner.Append(Said("draw:shadow") == "visible"
            ? $"<v:shadow on=\"t\" color=\"{Color("draw:shadow-color", "000000")}\" offset=\"{Number(Points("draw:shadow-offset-x", 0))}pt,{Number(Points("draw:shadow-offset-y", 0))}pt\" obscured=\"t\"/>"
            : "<v:shadow color=\"none [81]\" obscured=\"t\"/>");
        // The room every note of LibreOffice has round its text, a millimeter, is one a program chooses by itself, as Excel does.
        var sides = new[] { "left", "top", "right", "bottom" }.Select(side => Math.Clamp(OdsUnits.Points(Said("fo:padding-" + side)) ?? OdsUnits.Points(Said("fo:padding")) ?? 0, 0, 1584)).ToArray();
        var inset = Array.Exists(sides, s => Math.Abs(s - 72 / 25.4) > 0.01) ? $" inset=\"{string.Join(',', sides.Select(s => Number(s) + "pt"))}\"" : "";
        inner.Append("<v:path o:connecttype=\"none\"/><v:textbox style='mso-direction-alt:auto'").Append(inset).Append("><div style='text-align:left'></div></v:textbox>");
        if (inset.Length == 0)
            box.Append(" o:insetmode=\"auto\"");
        var fields = new StringBuilder();
        // LibreOffice goes by what the paragraphs say, not by what their box says of them (measured).
        var align = annotation.Elements(OdsNs.XText + "p").Select(p => styles.Said(styles.Find((string?)p.Attribute(OdsNs.XText + "style-name"), "paragraph"), "paragraph").GetValueOrDefault("fo:text-align")).FirstOrDefault()
            ?? Behind(style, "paragraph", []).GetValueOrDefault("fo:text-align");
        if (align switch { "center" => "Center", "end" or "right" => "Right", "justify" => "Justify", _ => null } is { } across)
            fields.Append("<x:TextHAlign>").Append(across).Append("</x:TextHAlign>");
        if (Said("draw:textarea-vertical-align") switch { "middle" => "Center", "bottom" => "Bottom", "justify" => "Justify", _ => null } is { } down)
            fields.Append("<x:TextVAlign>").Append(down).Append("</x:TextVAlign>");
        return (box.Append('>').Append(inner).ToString(), fields.ToString());
    }

    /// <summary>How a line is broken, by the names VML has for the dashes of Office; null for one that is not.</summary>
    string? Dashed(string? name, double width)
    {
        var dash = commonLooks?.Element(OdfNs.Office + "styles")?.Elements(OdfNs.Draw + "stroke-dash").FirstOrDefault(d => (string?)d.Attribute(OdfNs.Draw + "name") == name);
        return dash == null || OdfPaint.Dashes(dash, width) is not { } dashes ? null : (string?)dashes.Attribute("val") switch
        {
            "sysDash" => "shortdash", "sysDot" => "shortdot", "sysDashDot" => "shortdashdot", "sysDashDotDot" => "shortdashdotdot", "dot" => "dot", "dashDot" => "dashdot",
            "lgDash" => "longdash", "lgDashDot" => "longdashdot", "lgDashDotDot" => "longdashdotdot", _ => "dash",
        };
    }

    readonly Dictionary<(string? Box, string? Paragraph, string? Span), string> noteFonts = [];

    /// <summary>
    /// The text of a note, its white space collapsed as in cells: in pieces, each with its whole font as Excel writes them. Only a text of Excel's or our own that says nothing of its letters
    /// is one without a font.
    /// </summary>
    string Words(XElement annotation)
    {
        var name = (string?)annotation.Attribute(OdsNs.XDraw + "style-name");
        var paragraphs = annotation.Elements(OdsNs.XText + "p").Select(p =>
        {
            using var reader = p.CreateReader();
            reader.MoveToContent();
            return (Text: OdsText.Paragraph(reader), Style: (string?)p.Attribute(OdsNs.XText + "style-name"));
        }).ToList();
        var text = string.Join("\n", paragraphs.Select(p => p.Text.Text));
        if (text.Length == 0 || text.Length > MaxText || (ByExcel || Ours) && !paragraphs.Exists(p => p.Text.Runs.Exists(r => r.Style != null)))
            return XlsxStrings.Text(text.Length > MaxText ? text[..MaxText] : text);
        string Font(string? paragraph, string? span)
        {
            if (noteFonts.TryGetValue((name, paragraph, span), out var font))
                return font;
            var letters = ByExcel || Ours ? new Dictionary<string, string>(styles.Resolved(formats.DefaultStyle, "text"), StringComparer.Ordinal) : Behind(styles.Find(name, "graphic"), "text", UsualLetters);
            OdsStyles.Lay(letters, styles.Said(styles.Find(paragraph, "paragraph"), "text"));
            OdsStyles.Lay(letters, styles.Said(styles.Find(span, "text"), "text"));
            return noteFonts[(name, paragraph, span)] = formats.Font(letters).Replace("font>", "rPr>", StringComparison.Ordinal).Replace("<name ", "<rFont ", StringComparison.Ordinal);
        }
        var runs = new List<(string Font, StringBuilder Text)>();
        for (var i = 0; i < paragraphs.Count; i++)
        {
            var (paragraph, style) = paragraphs[i];
            foreach (var (part, span) in i == 0 ? paragraph.Runs : [("\n", null), .. paragraph.Runs])
            {
                // A line break has the look of what stands before it.
                var font = part == "\n" && span == null && runs.Count > 0 ? runs[^1].Font : Font(style, span);
                if (runs.Count == 0 || runs[^1].Font != font)
                    runs.Add((font, new StringBuilder()));
                runs[^1].Text.Append(part);
            }
        }
        return string.Concat(runs.Select(r => "<r>" + r.Font + XlsxStrings.Text(r.Text.ToString()) + "</r>"));
    }

    /// <summary>Where Excel puts a new note's box: right of its cell, from a row above it, four rows high.</summary>
    static string Anchor(int row, int column)
    {
        var top = Math.Max(row - 1, 0);
        var topOffset = row == 0 ? 2 : 10;
        var bottom = top + 4;
        var bottomOffset = row == 0 ? 4 : 16;
        return string.Join(", ", new[] { column + 1, 15, top, topOffset, column + 3, 15, bottom, bottomOffset }.Select(v => v.ToString(CultureInfo.InvariantCulture)));
    }
}
