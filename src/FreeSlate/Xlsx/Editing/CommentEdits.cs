using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Notes and threaded comments after an edit that moves cells (measured against Excel 16): each goes where its cell
/// goes and goes with it; the box of a note moves with its cell.
/// </summary>
static partial class CommentEdits
{
    public static void Rewrite(CellEdit edit)
    {
        foreach (var sheet in edit.Sheets)
        {
            if (sheet.Part == null)
                continue;
            var package = sheet.Workbook.Package;
            foreach (var relationship in package.Relationships(sheet.Part).ToList())
            {
                if (relationship.External || !package.Exists(relationship.Target))
                    continue;
                if (relationship.Is("comments"))
                    Comments(edit, sheet, relationship.Target, "comment");
                else if (relationship.Type.EndsWith("/threadedComment", StringComparison.Ordinal))
                    Comments(edit, sheet, relationship.Target, "threadedComment");
                else if (relationship.Is("vmlDrawing"))
                    Notes(edit, sheet, relationship.Target);
            }
        }
    }

    /// <summary>The comments of a part by their cells: each moves with its cell, or goes with it (a thread with its replies).</summary>
    static void Comments(CellEdit edit, Worksheet holder, string part, string element)
    {
        var package = holder.Workbook.Package;
        var document = package.ReadXml(part);
        var changed = false;
        var gone = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var comment in document.Root!.Descendants().Where(e => e.Name.LocalName == element).ToList())
        {
            if ((string?)comment.Attribute("ref") is not { } text || !CellRef.TryParse(text, out var cell))
                continue;
            var (sheet, row, column) = (holder, cell.Row, cell.Column);
            if (!edit.Place(ref sheet, ref row, ref column) || !ReferenceEquals(sheet, holder))
            {
                if ((string?)comment.Attribute("id") is { } id)
                    gone.Add(id);
                comment.Remove();
                changed = true;
            }
            else if (row != cell.Row || column != cell.Column)
            {
                comment.SetAttributeValue("ref", new CellRef(row, column).ToString());
                changed = true;
            }
        }
        // Replies go with the thread they answer.
        if (gone.Count > 0)
            document.Root.Descendants().Where(e => e.Name.LocalName == element && (string?)e.Attribute("parentId") is { } parent && gone.Contains(parent)).Remove();
        if (changed)
            package.Replace(part, PackageParts.Bytes(document));
    }

    [GeneratedRegex(@"<v:(shape|rect|roundrect|oval)\b.*?</v:\1>", RegexOptions.Singleline | RegexOptions.IgnoreCase)]
    private static partial Regex Shape();

    [GeneratedRegex(@"\bid=""_x0000_s(\d+)""", RegexOptions.IgnoreCase)]
    private static partial Regex ShapeId();

    /// <summary>A note of a cell as a copy takes it: the comment with its text and author, the shape of its box, and the part that stands in with the types and the pictures it names.</summary>
    internal sealed record Note(CellRef Cell, XElement Comment, string? Author, string Shape, string Part);

    const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string RelationshipTypes = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>The notes of cells of a range (not those of threaded comments, whose threads stay with their cells).</summary>
    internal static List<Note> Notes(Worksheet sheet, RangeRef range)
    {
        var notes = new List<Note>();
        if (sheet.Part == null)
            return notes;
        var package = sheet.Workbook.Package;
        var relationships = package.Relationships(sheet.Part);
        if (relationships.FirstOrDefault(r => r.Is("comments") && !r.External && package.Exists(r.Target)) is not { } comments
            || Drawing(sheet) is not { } drawing)
            return notes;
        var document = package.ReadXml(comments.Target);
        var authors = document.Root!.Descendants().Where(e => e.Name.LocalName == "author").Select(a => a.Value).ToList();
        var shapes = new Dictionary<CellRef, string>();
        foreach (Match shape in Shape().Matches(Encoding.UTF8.GetString(package.ReadBytes(drawing.Target))))
        {
            if (shape.Value.IndexOf("ObjectType=\"Note\"", StringComparison.OrdinalIgnoreCase) < 0)
                continue;
            var fields = Field().Matches(shape.Value).ToDictionary(m => m.Groups[1].Value.ToLowerInvariant(), m => m.Groups[2].Value.Trim());
            if (fields.TryGetValue("row", out var row) && fields.TryGetValue("column", out var column)
                && int.TryParse(row, NumberStyles.Integer, CultureInfo.InvariantCulture, out var r) && int.TryParse(column, NumberStyles.Integer, CultureInfo.InvariantCulture, out var c))
                shapes.TryAdd(new CellRef(r, c), shape.Value);
        }
        foreach (var comment in document.Root.Descendants().Where(e => e.Name.LocalName == "comment"))
        {
            if ((string?)comment.Attribute("ref") is not { } text || !CellRef.TryParse(text, out var cell) || !range.Contains(cell)
                || !shapes.TryGetValue(cell, out var shape))
                continue;
            var author = int.TryParse((string?)comment.Attribute("authorId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var index)
                && index >= 0 && index < authors.Count ? authors[index] : null;
            if (author != null && author.StartsWith("tc=", StringComparison.Ordinal))
                continue;
            notes.Add(new Note(cell, new XElement(comment), author, shape, drawing.Target));
        }
        return notes;
    }

    /// <summary>
    /// Puts notes at the cells their cells are copied or moved to, on the sheet given (which gets the parts notes need
    /// where it has none). A note moved keeps its box beside it; a copy's box keeps its size and lies right of its new
    /// cell, a little above it, as Excel puts it there (measured: the box of B3 from C+15 to E+15 pixels across,
    /// copied to N32, reaches from O+15 to Q+56 pixels and from 10 pixels above N32 down as far as it was high; B5's
    /// note moved to D10 of another sheet has its box 5 rows down and 2 columns right).
    /// </summary>
    internal static void Copy(Worksheet source, Worksheet sheet, List<Note> notes, int down, int right, bool moved = false)
    {
        if (notes.Count == 0 || sheet.Part == null)
            return;
        var package = sheet.Workbook.Package;
        var (comments, drawing) = Parts(sheet);
        var document = package.ReadXml(comments);
        var main = document.Root!.Name.Namespace;
        var list = document.Root.Element(main + "commentList");
        if (list == null)
            document.Root.Add(list = new XElement(main + "commentList"));
        var authors = document.Root.Element(main + "authors");
        if (authors == null)
            document.Root.AddFirst(authors = new XElement(main + "authors"));
        var text = Encoding.UTF8.GetString(package.ReadBytes(drawing));
        var next = sheet.Workbook.Legacy.NoteIds(drawing, notes.Count) - 1;
        var level = sheet.Workbook.Legacy.Read(drawing).NextLevel(next + 1);
        var (from, to) = (new DrawingEdits.Geometry(source), new DrawingEdits.Geometry(sheet));
        var shapes = new StringBuilder();
        var named = new List<(int Id, Note Note)>();
        foreach (var note in notes)
        {
            var cell = new CellRef(note.Cell.Row + down, note.Cell.Column + right);
            var comment = new XElement(note.Comment);
            comment.SetAttributeValue("ref", cell.ToString());
            comment.Attributes().Where(a => a.Name.LocalName == "uid").Remove();
            if (!ReferenceEquals(source, sheet))
                comment.SetAttributeValue("authorId", Author(authors, note.Author ?? ""));
            list.Add(comment);
            var shape = ShapeId().Replace(note.Shape, $"id=\"_x0000_s{(++next).ToString(CultureInfo.InvariantCulture)}\"", 1);
            // They lie over those that are there already, as new ones do (measured).
            shape = Level().Replace(shape, "z-index:" + level++.ToString(CultureInfo.InvariantCulture), 1);
            shape = Field().Replace(shape, field =>
            {
                var tag = field.Groups[1].Value;
                return field.Groups[1].Value.ToLowerInvariant() switch
                {
                    "row" => $"<x:{tag}>{cell.Row.ToString(CultureInfo.InvariantCulture)}</x:{tag}>",
                    "column" => $"<x:{tag}>{cell.Column.ToString(CultureInfo.InvariantCulture)}</x:{tag}>",
                    _ => $"<x:{tag}>{(moved ? Anchor(field.Groups[2].Value, down, right) : Box(field.Groups[2].Value, cell, from, to))}</x:{tag}>",
                };
            });
            shapes.Append(shape);
            if (!string.Equals(note.Part, drawing, StringComparison.OrdinalIgnoreCase) || !ReferenceEquals(source.Workbook, sheet.Workbook))
                named.Add((next, note));
        }
        package.Replace(comments, PackageParts.Bytes(document));
        var end = text.LastIndexOf("</xml>", StringComparison.OrdinalIgnoreCase);
        package.Replace(drawing, Encoding.UTF8.GetBytes(end < 0 ? text + shapes : text[..end] + shapes + text[end..]));
        if (named.Count > 0)
            Bring(source.Workbook, sheet.Workbook, drawing, named);
    }

    /// <summary>Brings what the boxes of copied notes name to the drawing they stand in now: the types of their outlines and the pictures they are filled with.</summary>
    static void Bring(Workbook from, Workbook book, string drawing, List<(int Id, Note Note)> notes)
    {
        var legacy = book.Legacy.Read(drawing);
        var changed = false;
        foreach (var (id, note) in notes)
        {
            if (Objects.ObjectCopies.TypeName().Match(note.Shape) is { Success: true } type && legacy.TypeMarkup(type.Groups[1].Value) == null && from.Legacy.Read(note.Part).TypeMarkup(type.Groups[1].Value) is { } markup)
            {
                legacy.AddType(type.Groups[1].Value, markup);
                changed = true;
            }
            if (!note.Shape.Contains("relid", StringComparison.OrdinalIgnoreCase) || legacy.Shapes.FirstOrDefault(s => s.Id == id) is not { Element: { } element } shape)
                continue;
            foreach (var picture in element.Descendants().Attributes(Objects.LegacyDrawing.O + "relid").ToList())
            {
                if (ReferenceEquals(from, book))
                    picture.Value = Objects.ObjectCopies.Related(book.Package, note.Part, drawing, picture.Value) ?? "";
                else
                    picture.Value = from.Package.Relationship(note.Part, picture.Value) is { External: false } link && from.Package.Exists(link.Target)
                        ? Drawings.DrawingMarkup.AddPicture(book.Package, drawing, from.Package.ReadBytes(link.Target)) : "";
            }
            shape.Changed();
            changed = true;
        }
        if (changed)
            legacy.Write();
    }

    /// <summary>The index of an author in a list of authors, added where the list has no such author.</summary>
    static int Author(XElement authors, string name)
    {
        var list = authors.Elements(authors.Name.Namespace + "author").ToList();
        var at = list.FindIndex(a => a.Value == name);
        if (at >= 0)
            return at;
        authors.Add(new XElement(authors.Name.Namespace + "author", name));
        return list.Count;
    }

    [GeneratedRegex(@"<o:idmap\b[^>]*\bdata=""(\d+)", RegexOptions.IgnoreCase)]
    private static partial Regex IdMap();

    [GeneratedRegex(@"\bz-index\s*:\s*-?\d+", RegexOptions.IgnoreCase)]
    private static partial Regex Level();

    /// <summary>
    /// The VML drawing with a sheet's notes: the one the sheet names for its objects, which its controls share. Another may
    /// hold the pictures of its headers and footers.
    /// </summary>
    static Opc.Relationship? Drawing(Worksheet sheet) => Objects.LegacyDrawing.Relationship(sheet) ?? sheet.Workbook.Package.Relationships(sheet.Part!)
        .FirstOrDefault(r => r.Is("vmlDrawing") && !r.External && sheet.Workbook.Package.Exists(r.Target)
            && !sheet.Sections.Exists(s => s.Name == "legacyDrawingHF" && s.Markup != null && s.Markup.Contains($"\"{r.Id}\"", StringComparison.Ordinal)));

    /// <summary>The type the shapes of notes name, a box of text.</summary>
    const string BoxType = "<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"><v:stroke joinstyle=\"miter\"/>"
        + "<v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>";

    /// <summary>The comments part and the drawing of a sheet's notes, made (with the sheet's legacy drawing) where it has none.</summary>
    static (string Comments, string Drawing) Parts(Worksheet sheet)
    {
        var package = sheet.Workbook.Package;
        var relationships = package.Relationships(sheet.Part!);
        var comments = relationships.FirstOrDefault(r => r.Is("comments") && !r.External && package.Exists(r.Target))?.Target;
        var drawing = Drawing(sheet)?.Target;
        if (comments == null)
        {
            comments = SheetParts.Free(package, "/xl/comments", ".xml");
            var markup = $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<comments xmlns=\"{Main}\"><authors/><commentList/></comments>";
            SheetParts.Add(package, sheet.Part!, comments, Encoding.UTF8.GetBytes(markup), RelationshipTypes + "/comments",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml");
        }
        if (drawing == null)
        {
            // A block of shape ids of its own: one past those of the workbook's other drawings.
            var block = 1 + package.PartNames.Where(n => n.EndsWith(".vml", StringComparison.OrdinalIgnoreCase))
                .Select(n => IdMap().Match(Encoding.UTF8.GetString(package.ReadBytes(n))))
                .Select(m => m.Success && int.TryParse(m.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var n) ? n : 0)
                .DefaultIfEmpty(0).Max();
            drawing = SheetParts.Free(package, "/xl/drawings/vmlDrawing", ".vml");
            var markup = "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">"
                + $"<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"{block.ToString(CultureInfo.InvariantCulture)}\"/></o:shapelayout>"
                + BoxType + "</xml>";
            var id = SheetParts.Add(package, sheet.Part!, drawing, Encoding.UTF8.GetBytes(markup), RelationshipTypes + "/vmlDrawing",
                "application/vnd.openxmlformats-officedocument.vmlDrawing");
            var section = new XElement(XNamespace.Get(sheet.MainNamespace) + "legacyDrawing", new XAttribute(XNamespace.Xmlns + "r", RelationshipTypes), new XAttribute(XName.Get("id", RelationshipTypes), id));
            RangeEditor.Insert(sheet, "legacyDrawing", section.ToString(SaveOptions.DisableFormatting));
            sheet.MarkupChanged();
        }
        else if (sheet.Workbook.Legacy.Read(drawing) is var shared && shared.TypeMarkup("_x0000_t202") == null)
        {
            shared.AddType("_x0000_t202", BoxType);
            shared.Write();
        }
        return (comments, drawing);
    }

    /// <summary>A copied note's box (an x:Anchor in pixels): as large as it was, right of its new cell and 10 pixels above it.</summary>
    static string Box(string anchor, CellRef cell, DrawingEdits.Geometry source, DrawingEdits.Geometry geometry)
    {
        const long Pixel = 9525;
        var parts = anchor.Split(',');
        var values = new int[8];
        if (parts.Length != 8 || parts.Select((p, i) => int.TryParse(p.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out values[i])).Any(ok => !ok))
            return anchor;
        var (left, top) = source.Place((values[0], values[1] * Pixel, values[2], values[3] * Pixel));
        var (right, bottom) = source.Place((values[4], values[5] * Pixel, values[6], values[7] * Pixel));
        var (x, _) = geometry.Place((cell.Column + 1, 15 * Pixel, cell.Row, 0));
        var (_, y) = geometry.Place((cell.Column, 0, cell.Row, 0));
        // Two pixels below the sheet's edge at the least (measured).
        y = Math.Max(2 * Pixel, y - 10 * Pixel);
        var from = geometry.Marker(x, y);
        var to = geometry.Marker(x + (right - left), y + (bottom - top));
        int[] made = [from.Column, (int)(from.ColumnOffset / Pixel), from.Row, (int)(from.RowOffset / Pixel), to.Column, (int)(to.ColumnOffset / Pixel), to.Row, (int)(to.RowOffset / Pixel)];
        return string.Join(", ", made.Select(v => v.ToString(CultureInfo.InvariantCulture)));
    }

    [GeneratedRegex(@"<x:(Row|Column|Anchor)>([^<]*)</x:\1>", RegexOptions.IgnoreCase)]
    private static partial Regex Field();

    /// <summary>
    /// The shapes of notes in a VML part, written as Excel writes them (not always well-formed XML): each note's cell
    /// (x:Row, x:Column) moves with the cell, and its box (x:Anchor: left column, offset, top row, offset, right column,
    /// offset, bottom row, offset) moves with it; a note whose cell is gone goes.
    /// </summary>
    static void Notes(CellEdit edit, Worksheet holder, string part)
    {
        var package = holder.Workbook.Package;
        var text = Encoding.UTF8.GetString(package.ReadBytes(part));
        var changed = false;
        var result = Shape().Replace(text, shape =>
        {
            var value = shape.Value;
            if (value.IndexOf("ObjectType=\"Note\"", StringComparison.OrdinalIgnoreCase) < 0)
                return value;
            var fields = Field().Matches(value).ToDictionary(m => m.Groups[1].Value.ToLowerInvariant(), m => m.Groups[2].Value);
            if (!fields.TryGetValue("row", out var rowText) || !fields.TryGetValue("column", out var columnText)
                || !int.TryParse(rowText.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var r)
                || !int.TryParse(columnText.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var c))
                return value;
            var (sheet, row, column) = (holder, r, c);
            if (!edit.Place(ref sheet, ref row, ref column) || !ReferenceEquals(sheet, holder))
            {
                changed = true;
                return "";
            }
            if (row == r && column == c)
                return value;
            var moved = Field().Replace(value, field =>
            {
                var name = field.Groups[1].Value.ToLowerInvariant();
                var tag = field.Groups[1].Value;
                return name switch
                {
                    "row" => $"<x:{tag}>{row.ToString(CultureInfo.InvariantCulture)}</x:{tag}>",
                    "column" => $"<x:{tag}>{column.ToString(CultureInfo.InvariantCulture)}</x:{tag}>",
                    _ => $"<x:{tag}>{Anchor(field.Groups[2].Value, row - r, column - c)}</x:{tag}>",
                };
            });
            changed |= moved != value;
            return moved;
        });
        if (changed)
            package.Replace(part, Encoding.UTF8.GetBytes(result));
    }

    /// <summary>
    /// A note's box moved by as many rows and columns as its cell (measured: the box keeps its place beside the
    /// cell, neither growing with rows put in under it nor shrinking with rows taken out there).
    /// </summary>
    static string Anchor(string anchor, int rows, int columns)
    {
        var parts = anchor.Split(',');
        if (parts.Length != 8)
            return anchor;
        var values = new int[8];
        for (var i = 0; i < 8; i++)
        {
            if (!int.TryParse(parts[i].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out values[i]))
                return anchor;
        }
        values[0] = Math.Clamp(values[0] + columns, 0, Grid.Columns - 1);
        values[4] = Math.Clamp(values[4] + columns, 0, Grid.Columns - 1);
        values[2] = Math.Clamp(values[2] + rows, 0, Grid.Rows - 1);
        values[6] = Math.Clamp(values[6] + rows, 0, Grid.Rows - 1);
        var changed = false;
        for (var i = 0; i < 8; i++)
            changed |= parts[i].Trim() != values[i].ToString(CultureInfo.InvariantCulture);
        if (!changed)
            return anchor;
        // As written: the numbers with the blanks that stood before them.
        var written = new StringBuilder();
        for (var i = 0; i < 8; i++)
        {
            if (i > 0)
                written.Append(',');
            var blank = parts[i].Length - parts[i].TrimStart().Length;
            written.Append(parts[i], 0, blank).Append(values[i].ToString(CultureInfo.InvariantCulture));
        }
        return written.ToString();
    }
}

/// <summary>The formulas of the workbook's charts: their series, categories, titles and labels name cells that move.</summary>
static class ChartEdits
{
    public static void Rewrite(Workbook book, ReferenceRewriter rewriter)
    {
        var package = book.Package;
        foreach (var part in package.PartNames.ToList())
        {
            if (!part.StartsWith("/xl/charts/chart", StringComparison.OrdinalIgnoreCase) || !part.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                continue;
            XDocument document;
            try
            {
                document = package.ReadXml(part);
            }
            catch (System.Xml.XmlException)
            {
                continue;
            }
            var changed = false;
            // What stands aside of a chart, a series left out or names of hidden cells, refers to its cells by an sqref.
            foreach (var formula in document.Root!.Descendants().Where(e => e.Name.LocalName is "f" or "sqref" && !e.HasElements))
            {
                if (FormulaParser.TryParse(formula.Value, 0, 0) is { } parsed && rewriter.Fixed(parsed, null) is { } rewritten)
                {
                    formula.Value = FormulaWriter.Write(rewritten, 0, 0);
                    changed = true;
                }
            }
            if (changed)
                package.Replace(part, PackageParts.Bytes(document));
        }
        Objects.ObjectEdits.Formulas(book.Sheets, rewriter.Fixed);
        Charts.ExtendedCharts.Settle(book);
    }
}

/// <summary>The sources of pivot caches and the places of pivot tables on the edited sheet.</summary>
static class PivotEdits
{
    public static void Rewrite(CellEdit edit)
    {
        var sheet = edit.Sheet;
        var book = sheet.Workbook;
        var package = book.Package;
        foreach (var part in package.PartNames.ToList())
        {
            if (!part.StartsWith("/xl/pivotCache/pivotCacheDefinition", StringComparison.OrdinalIgnoreCase))
                continue;
            var document = package.ReadXml(part);
            var changed = false;
            foreach (var source in document.Root!.Descendants().Where(e => e.Name.LocalName is "worksheetSource" or "rangeSet"))
            {
                if (!string.Equals((string?)source.Attribute("sheet"), sheet.Name, StringComparison.OrdinalIgnoreCase)
                    || (string?)source.Attribute("ref") is not { } text || !RangeRef.TryParse(text, out var range))
                    continue;
                var (named, area) = (sheet, range);
                if (edit.Map(ref named, ref area, false) == Fate.Moved)
                {
                    source.SetAttributeValue("ref", area.ToMarkup());
                    if (!ReferenceEquals(named, sheet))
                        source.SetAttributeValue("sheet", named.Name);
                    changed = true;
                }
            }
            if (changed)
                package.Replace(part, PackageParts.Bytes(document));
        }
        if (sheet.Part == null)
            return;
        foreach (var relationship in package.Relationships(sheet.Part).Where(r => r.Is("pivotTable") && !r.External && package.Exists(r.Target)).ToList())
        {
            var document = package.ReadXml(relationship.Target);
            var location = document.Root!.Elements().FirstOrDefault(e => e.Name.LocalName == "location");
            if ((string?)location?.Attribute("ref") is not { } text || !RangeRef.TryParse(text, out var range))
                continue;
            var (named, area) = (sheet, range);
            if (edit.Map(ref named, ref area, false) == Fate.Moved)
            {
                location!.SetAttributeValue("ref", area.ToMarkup());
                package.Replace(relationship.Target, PackageParts.Bytes(document));
            }
        }
    }
}
