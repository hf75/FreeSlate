using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Editing;

// Notes written, shown and taken away.
static partial class CommentEdits
{
    /// <summary>The text of a comment: its runs one after the other.</summary>
    public static string Text(XElement comment)
    {
        var text = comment.Elements().FirstOrDefault(e => e.Name.LocalName == "text");
        return text == null ? "" : string.Concat(text.Descendants().Where(e => e.Name.LocalName == "t" && e.Parent!.Name.LocalName != "rPh").Select(e => Strings.XString.Decode(e.Value)));
    }

    /// <summary>Gives a cell a note of a text, in the font Excel writes notes in, or its note another text, in the font of the first character it had (both measured).</summary>
    public static void Set(Worksheet sheet, CellRef cell, string text, string? author, double? width, double? height)
    {
        Unthreaded(sheet, cell);
        // Excel cuts a note as it cuts the text of a cell (measured).
        text = Openable.Text(text);
        var first = Notes(sheet, new RangeRef(cell)) is [{ Comment: var comment }, ..]
            ? comment.Elements().FirstOrDefault(e => e.Name.LocalName == "text")?.Elements().FirstOrDefault(e => e.Name.LocalName == "r")?.Elements().FirstOrDefault(e => e.Name.LocalName == "rPr") : null;
        Put(sheet, cell, main =>
        {
            XElement Value(string name, string value) => new(main + name, new XAttribute("val", value));
            return new XElement(main + "text", text.Length == 0 ? null : new XElement(main + "r",
                first != null ? new XElement(first) : new XElement(main + "rPr", new XElement(main + "b"), Value("sz", "9"), new XElement(main + "color", new XAttribute("indexed", "81")), Value("rFont", "Segoe UI"), Value("family", "2")),
                new XElement(main + "t", text.Trim() != text || text.Contains('\n') ? new XAttribute(XNamespace.Xml + "space", "preserve") : null, Strings.XString.Encode(text))));
        }, author, width, height);
    }

    /// <summary>Gives a cell a note of pieces in fonts of their own, or its note such a text.</summary>
    public static void Set(Worksheet sheet, CellRef cell, IReadOnlyList<Strings.RichTextRun> runs)
    {
        Unthreaded(sheet, cell);
        Put(sheet, cell, main =>
        {
            var joined = new List<Strings.RichTextRun>();
            foreach (var run in runs.Where(r => r.Text.Length > 0))
            {
                if (joined.Count > 0 && joined[^1].Font == run.Font)
                    joined[^1] = run with { Text = joined[^1].Text + run.Text };
                else
                    joined.Add(run);
            }
            return new XElement(main + "text", joined.Select(run => new XElement(main + "r", Styles.Stylesheet.RunProperties(run.Font, main),
                new XElement(main + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), Strings.XString.Encode(run.Text)))));
        }, null, null, null);
    }

    static void Unthreaded(Worksheet sheet, CellRef cell)
    {
        if (sheet.Part == null)
            throw new InvalidOperationException($"The sheet {sheet.Name} has no part.");
        var package = sheet.Workbook.Package;
        if (package.Relationships(sheet.Part).Any(r => !r.External && r.Type.EndsWith("/threadedComment", StringComparison.Ordinal) && package.Exists(r.Target)
                && package.ReadXml(r.Target).Descendants().Any(e => e.Name.LocalName == "threadedComment" && (string?)e.Attribute("ref") == cell.ToString())))
            throw new InvalidOperationException($"The cell {cell} has a thread of comments, which takes no note.");
    }

    /// <summary>Writes a note at a cell with what it says, or gives the one it has other words.</summary>
    internal static void Put(Worksheet sheet, CellRef cell, Func<XNamespace, XElement> words, string? author, double? width, double? height)
    {
        var package = sheet.Workbook.Package;
        var had = Notes(sheet, new RangeRef(cell.Row, cell.Column, cell.Row, cell.Column)).Count > 0;
        if (had && (width != null || height != null))
        {
            Remove(sheet, cell);
            had = false;
        }
        var (comments, drawing) = Parts(sheet);
        var document = package.ReadXml(comments);
        var main = document.Root!.Name.Namespace;
        var list = SheetSections.Child(document.Root, "commentList", "authors", "commentList");
        var authors = SheetSections.Child(document.Root, "authors", "authors", "commentList");
        var written = words(main);
        if (had)
        {
            var comment = list.Elements(main + "comment").First(e => (string?)e.Attribute("ref") == cell.ToString());
            comment.Elements(main + "text").Remove();
            comment.AddFirst(written);
            if (author != null)
                comment.SetAttributeValue("authorId", Author(authors, author));
            package.Replace(comments, PackageParts.Bytes(document));
            new NoteBox(sheet, cell).Refit();
            return;
        }
        // The notes stand in the order of their cells, row by row.
        var made = new XElement(main + "comment", new XAttribute("ref", cell.ToString()), new XAttribute("authorId", Author(authors, author ?? "")), new XAttribute("shapeId", "0"), written);
        var after = list.Elements(main + "comment").LastOrDefault(e => CellRef.TryParse((string?)e.Attribute("ref"), out var other) && other.CompareTo(cell) < 0);
        if (after != null)
            after.AddAfterSelf(made);
        else
            list.AddFirst(made);
        package.Replace(comments, PackageParts.Bytes(document));

        var shapes = Objects.LegacyDrawing.TextOf(package, drawing);
        var id = sheet.Workbook.Legacy.NoteIds(drawing);
        var (wide, high) = (Pixels(width, 128), Pixels(height, 86));
        string Number(double value) => value.ToString("0.##", CultureInfo.InvariantCulture);
        var shape = $"<v:shape id=\"_x0000_s{id.ToString(CultureInfo.InvariantCulture)}\" type=\"#_x0000_t202\" style='position:absolute;margin-left:59.25pt;margin-top:1.5pt;"
            + $"width:{Number(wide * 0.75)}pt;height:{Number(high * 0.75)}pt;z-index:{sheet.Workbook.Legacy.Read(drawing).NextLevel(id).ToString(CultureInfo.InvariantCulture)};visibility:hidden' {NewBox}"
            + $"<x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>{Beside(cell, wide, high, new DrawingEdits.Geometry(sheet))}</x:Anchor><x:AutoFill>False</x:AutoFill>"
            + $"<x:Row>{cell.Row.ToString(CultureInfo.InvariantCulture)}</x:Row><x:Column>{cell.Column.ToString(CultureInfo.InvariantCulture)}</x:Column></x:ClientData></v:shape>";
        var end = shapes.LastIndexOf("</xml>", StringComparison.OrdinalIgnoreCase);
        package.Replace(drawing, Encoding.UTF8.GetBytes(end < 0 ? shapes + shape : shapes[..end] + shape + shapes[end..]));

        static int Pixels(double? points, int usual) => points is { } given ? Math.Max(1, (int)Math.Round(given * 4 / 3, MidpointRounding.AwayFromZero)) : usual;
    }

    /// <summary>
    /// How the box of a new note looks, as Excel writes it: the colors Windows has for hints, and a shadow that is not seen. (To a box with the color "#ffffe1", which older versions wrote, Excel gives
    /// its usual colors, whatever is said of its line and its shadow; measured.)
    /// </summary>
    internal const string NewBox = "fillcolor=\"infoBackground [80]\" strokecolor=\"none [81]\" o:insetmode=\"auto\"><v:fill color2=\"infoBackground [80]\"/><v:shadow color=\"none [81]\" obscured=\"t\"/>"
        + "<v:path o:connecttype=\"none\"/><v:textbox style='mso-direction-alt:auto'><div style='text-align:left'></div></v:textbox>";

    /// <summary>
    /// Where a new note's box lies: 15 pixels right of its cell and 10 above it, 2 pixels from the sheet's top at least
    /// (measured); at the sheet's right edge it ends 15 pixels left of its cell, and at the bottom 12 pixels above the end.
    /// </summary>
    internal static string Beside(CellRef cell, int width, int height, DrawingEdits.Geometry geometry)
    {
        const long Pixel = 9525;
        var (left, top) = geometry.Place((cell.Column, 0, cell.Row, 0));
        var (right, bottom) = geometry.Place((cell.Column + 1, 0, cell.Row, 0));
        var (_, end) = geometry.Place((0, 0, Grid.Rows - 1, geometry.DefaultRow * Pixel));
        var (edge, _) = geometry.Place((Grid.Columns, 0, 0, 0));
        var x = right + (15 + width) * Pixel <= edge ? right + 15 * Pixel : Math.Max(0, left - (15 + width) * Pixel);
        var y = Math.Max(2 * Pixel, Math.Min(top - 10 * Pixel, end - (12 + height) * Pixel));
        _ = bottom;
        var (from, to) = (geometry.Marker(x, y), geometry.Marker(x + width * Pixel, y + height * Pixel));
        long[] made = [from.Column, from.ColumnOffset / Pixel, from.Row, from.RowOffset / Pixel, to.Column, to.ColumnOffset / Pixel, to.Row, to.RowOffset / Pixel];
        return string.Join(", ", made.Select(v => v.ToString(CultureInfo.InvariantCulture)));
    }

    /// <summary>Shows a note's box always or not; false for a cell without a note.</summary>
    public static bool Show(Worksheet sheet, CellRef cell, bool visible) => Change(sheet, cell, shape =>
    {
        shape = VisibleElement().Replace(shape, "");
        shape = VisibilityStyle().Replace(shape, visible ? "visibility:visible" : "visibility:hidden", 1);
        return visible ? shape.Replace("</x:ClientData>", "<x:Visible/></x:ClientData>", StringComparison.OrdinalIgnoreCase) : shape;
    });

    /// <summary>Whether a note's box always shows: the word may stand there and say that it does not.</summary>
    internal static bool Shows(string shape) => VisibleElement().Match(shape) is { Success: true } said && !said.Value.Contains(">False<", StringComparison.OrdinalIgnoreCase) && !said.Value.Contains(">f<", StringComparison.Ordinal);

    [System.Text.RegularExpressions.GeneratedRegex(@"<x:Visible\s*/>|<x:Visible>[^<]*</x:Visible>", System.Text.RegularExpressions.RegexOptions.IgnoreCase)]
    private static partial System.Text.RegularExpressions.Regex VisibleElement();

    [System.Text.RegularExpressions.GeneratedRegex(@"visibility:\s*\w+", System.Text.RegularExpressions.RegexOptions.IgnoreCase)]
    private static partial System.Text.RegularExpressions.Regex VisibilityStyle();

    /// <summary>Takes a cell's note away, with its box; the last one takes the sheet's parts for notes with it.</summary>
    public static bool Remove(Worksheet sheet, CellRef cell)
    {
        if (!Change(sheet, cell, _ => ""))
            return false;
        var package = sheet.Workbook.Package;
        var relationships = package.Relationships(sheet.Part!);
        if (relationships.FirstOrDefault(r => r.Is("comments") && !r.External && package.Exists(r.Target)) is not { } comments)
            return true;
        var document = package.ReadXml(comments.Target);
        document.Root!.Descendants().Where(e => e.Name.LocalName == "comment" && (string?)e.Attribute("ref") == cell.ToString()).Remove();
        if (document.Root.Descendants().Any(e => e.Name.LocalName == "comment"))
        {
            package.Replace(comments.Target, PackageParts.Bytes(document));
            return true;
        }
        SheetParts.Remove(package, sheet.Part!, comments);
        // The drawing goes where it held nothing but the notes.
        if (Drawing(sheet) is { } drawing && sheet.Workbook.Legacy.Read(drawing.Target).Shapes.Count == 0
            && sheet.Sections.Find(s => s.Name == "legacyDrawing" && s.Markup != null && s.Markup.Contains($"\"{drawing.Id}\"", StringComparison.Ordinal)) is { } section)
        {
            SheetParts.Remove(package, sheet.Part!, drawing);
            sheet.Sections.Remove(section);
        }
        return true;
    }

    /// <summary>Changes the shape of a cell's note; false where there is none.</summary>
    static bool Change(Worksheet sheet, CellRef cell, Func<string, string> change)
    {
        if (sheet.Part == null)
            return false;
        var package = sheet.Workbook.Package;
        if (Drawing(sheet) is not { } drawing)
            return false;
        var found = false;
        var text = Shape().Replace(Objects.LegacyDrawing.TextOf(package, drawing.Target), shape =>
        {
            var value = shape.Value;
            if (found || value.IndexOf("ObjectType=\"Note\"", StringComparison.OrdinalIgnoreCase) < 0)
                return value;
            var fields = Field().Matches(value).ToDictionary(m => m.Groups[1].Value.ToLowerInvariant(), m => m.Groups[2].Value.Trim());
            if (fields.GetValueOrDefault("row") != cell.Row.ToString(CultureInfo.InvariantCulture) || fields.GetValueOrDefault("column") != cell.Column.ToString(CultureInfo.InvariantCulture))
                return value;
            found = true;
            return change(value);
        });
        if (found)
            package.Replace(drawing.Target, Encoding.UTF8.GetBytes(text));
        return found;
    }
}
