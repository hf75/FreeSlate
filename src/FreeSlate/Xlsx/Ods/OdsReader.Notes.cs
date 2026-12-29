using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Odf;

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
        if (!boxes.TryGetValue(from, out var placed) || placed.Boxes.TrueForAll(b => b == null))
            return;
        var geometry = new Editing.DrawingEdits.Geometry(sheet);
        var next = 0;
        var markup = AnchorMarkup().Replace(Encoding.UTF8.GetString(sheet.Workbook.Package.ReadBytes("/" + placed.Part)), anchor =>
        {
            if (next >= placed.Boxes.Count || placed.Boxes[next++] is not var (x, y, width, height))
                return anchor.Value;
            // A box begins with a pixel and is so many of them wide and high wherever it begins.
            static long Pixels(long emu) => (emu + 4762) / 9525;
            static long Emu(double points) => (long)Math.Round(Math.Max(0, points) / 0.75, MidpointRounding.AwayFromZero) * 9525;
            var (from, to) = (geometry.Marker(Emu(x), Emu(y)), geometry.Marker(Emu(x) + Emu(width), Emu(y) + Emu(height)));
            return "<x:Anchor>" + string.Join(", ", new[] { from.Column, Pixels(from.ColumnOffset), from.Row, Pixels(from.RowOffset), to.Column, Pixels(to.ColumnOffset), to.Row, Pixels(to.RowOffset) }
                .Select(v => v.ToString(CultureInfo.InvariantCulture))) + "</x:Anchor>";
        });
        sheet.Workbook.Package.Replace("/" + placed.Part, Encoding.UTF8.GetBytes(markup));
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
        ["draw:stroke"] = "solid", ["draw:fill"] = "solid", ["draw:fill-color"] = "#ffffc0", ["draw:shadow"] = "visible", ["draw:shadow-offset-x"] = "0.1cm", ["draw:shadow-offset-y"] = "0.1cm",
        ["fo:padding-left"] = "0.1cm", ["fo:padding-top"] = "0.1cm", ["fo:padding-right"] = "0.1cm", ["fo:padding-bottom"] = "0.1cm",
    };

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
        var look = Behind(style, "graphic", UsualBox);
        if (style?.Properties.TryGetValue("graphic", out var own) == true)
            OdsStyles.Lay(look, own);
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
        var align = annotation.Elements(OdsNs.XText + "p").Select(p => styles.Said(styles.Find((string?)p.Attribute(OdsNs.XText + "style-name"), "paragraph"), "paragraph").GetValueOrDefault("fo:text-align")).FirstOrDefault();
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
