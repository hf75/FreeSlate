using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Odf;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Ods;

// Pictures, charts, shapes and groups, each in the cell it begins in. What writes the shapes of presentations writes
// them; charts are written here, for they show the sheets' cells.
sealed partial class OdsWriter
{
    /// <summary>The package, and the styles and definitions of what is drawn, whose names begin with a letter of their own beside those of the cells.</summary>
    readonly OdfOutput output;

    static XName Drawn(string name) => OdfNs.Draw + name;

    /// <summary>What writes the shapes of a drawing, with the page they are drawn on.</summary>
    readonly Dictionary<string, (OdfShapeWriter Writer, OdfShapeWriter.Sheet Page, SheetDrawings Drawings)> grounds = new(StringComparer.Ordinal);

    (OdfShapeWriter Writer, OdfShapeWriter.Sheet Page, SheetDrawings Drawings) PageOf(Worksheet sheet, string part)
    {
        if (grounds.TryGetValue(part, out var known))
            return known;
        var drawings = SheetDrawings.Of(sheet, part);
        var (context, renderer) = drawings.Looks();
        // Shapes are called by names only where lines hold on to some.
        var held = part.Length > 0 ? sheet.Drawings.Where(d => d.Kept == null && d.Kind is DrawingKind.Shape or DrawingKind.Picture or DrawingKind.Connector or DrawingKind.Group).Select(d => d.Markup).ToList() : [];
        var fastened = held.Exists(s => s.Descendants().Any(e => e.Name == Ns.A + "stCxn" || e.Name == Ns.A + "endCxn"));
        var page = new OdfShapeWriter.Sheet(renderer, renderer.Page, part, Held: false, Prefix: fastened ? $"sheet{(grounds.Count + 1).ToString(CultureInfo.InvariantCulture)}_" : null)
        {
            Leads = link => ObjectLinks.Read(book.Package, part, link.Parent) is { } to ? Target(new Hyperlink(default, to.Address, to.Location, to.Tip), sheet) : null,
            Cells = formula => Charted(sheet, formula),
        };
        var writer = new OdfShapeWriter(output, context);
        if (fastened)
            writer.Know(held.Select(s => SheetDrawings.AsSlide(s)), page);
        return grounds[part] = (writer, page, drawings);
    }

    /// <summary>The cells a reference of a chart names as addresses, one after the other; null where it names none of this workbook.</summary>
    string? Charted(Worksheet sheet, string reference)
    {
        var ranges = new List<(Worksheet Sheet, RangeRef Range)>();
        if (Formulas.FormulaParser.TryParse(reference.TrimStart('='), 0, 0) is not { } parsed || !Take(parsed.Root) || ranges.Count == 0)
            return null;
        // The sheet is named without a sign of fixed places, which Excel would take for a part of its name.
        return string.Join(" ", ranges.Select(r => OdsFormulaWriter.Address(r.Sheet, r.Range, absolute: true)[1..].Replace(":$" + OdsFormulaWriter.Quoted(r.Sheet.Name) + ".", ":.", StringComparison.Ordinal)));

        Worksheet? Named(string name) => book.Sheets.FirstOrDefault(s => s.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
        bool Take(Formulas.Node node)
        {
            switch (node)
            {
                case Formulas.ParenNode paren:
                    return Take(paren.Inner);
                case Formulas.BinaryNode { Op: Formulas.BinaryOp.Union }:
                    var areas = new Stack<Formulas.Node>();
                    for (; node is Formulas.BinaryNode { Op: Formulas.BinaryOp.Union } both; node = both.Left)
                        areas.Push(both.Right);
                    var taken = Take(node);
                    while (taken && areas.TryPop(out var area))
                        taken = Take(area);
                    return taken;
                case Formulas.RefNode { Sheet: { Book: null or "0", First: { } first, Last: null } } cells when Named(first) is { } there:
                    ranges.Add((there, cells.Resolve(0, 0)));
                    return true;
                case Formulas.NameNode name when book.Names.Find(name.Name, name.Sheet?.First is { } home ? Named(home) : sheet)?.Parts is { Root: Formulas.RefNode } at:
                    return Take(at.Root);
                default:
                    return false;
            }
        }
    }

    /// <summary>Drawings that hang on no cell, and those of a sheet without cells: measured from the sheet's corner.</summary>
    void Overlay(Worksheet sheet, List<(SheetDrawing Drawing, int Height)> loose)
    {
        var shapes = Xlsb.Markup.Piece();
        foreach (var (drawing, over) in loose)
            Draw(shapes, sheet, drawing, over);
        // The slicers of a sheet write nothing.
        if (shapes.Length > 0)
            body.Start("table:shapes").Raw(shapes.Written).End();
    }

    /// <summary>
    /// Where an object ends that grows with its cells. One that is turned ends where its box would as if it were not, seen from where its
    /// corner came to lie: LibreOffice stretches the object to that place (measured).
    /// </summary>
    (int Row, int Column, double Left, double Top)? Ends(Worksheet sheet, SheetDrawing drawing, XElement element)
    {
        if ((string?)element.Attribute(Drawn("transform")) is not { } turned || Begins(sheet, drawing) is not { } from)
            return drawing.To is { } to ? Within(sheet, to) : null;
        var (across, down) = OdfMatrix.Parse(turned).Apply(0, 0);
        double Size(string name) => OdfUnits.Points((string?)element.Attribute(OdfNs.Svg + name)) ?? 0;
        return Reached(Measured(sheet), (from.Row, from.Column), across + Size("width"), down + Size("height"));
    }

    /// <summary>The cell a place lies in that is so many points to the right of another cell's corner and below it, and how far it lies in it.</summary>
    static (int Row, int Column, double Left, double Top)? Reached(DrawingEdits.Geometry cells, (int Row, int Column) from, double across, double down)
    {
        var (left, top) = cells.Place((from.Column, 0, from.Row, 0));
        var (x, y) = (left + (long)(across * OdfUnits.EmuPerPoint), top + (long)(down * OdfUnits.EmuPerPoint));
        if (x < 0 || y < 0)
            return null;
        cells.Reach(y);
        var (column, aside, row, below) = cells.Marker(x, y);
        return (row, column, aside / OdfUnits.EmuPerPoint, below / OdfUnits.EmuPerPoint);
    }

    /// <summary>Like <see cref="measured"/>, with the sizes the file says where another program wrote it.</summary>
    (Worksheet? Sheet, DrawingEdits.Geometry? Cells) exactly;

    DrawingEdits.Geometry Exactly(Worksheet sheet)
    {
        if (book.Said == null)
            return Measured(sheet);
        if (exactly.Sheet != sheet)
            exactly = (sheet, new DrawingEdits.Geometry(sheet, said: book.Said));
        return exactly.Cells!;
    }

    /// <summary>
    /// A corner as far into its cell as that reaches: where columns or rows were made smaller, the workbook still holds how far it lay in them before, which LibreOffice
    /// would take at its word (measured).
    /// </summary>
    (int Row, int Column, double Left, double Top) Within(Worksheet sheet, (int Row, int Column, double Left, double Top) corner)
    {
        var cells = Measured(sheet);
        var ((left, top), (right, bottom)) = (cells.Place((corner.Column, 0, corner.Row, 0)), cells.Place((corner.Column, int.MaxValue, corner.Row, int.MaxValue)));
        return corner with { Left = Math.Min(corner.Left, (right - left) / OdfUnits.EmuPerPoint), Top = Math.Min(corner.Top, (bottom - top) / OdfUnits.EmuPerPoint) };
    }

    /// <summary>
    /// The cell a drawing begins in, and how far from its corner. LibreOffice hides together with a row or a column whatever begins in it (measured), so that a drawing that
    /// begins in hidden cells and reaches out of them is said to begin in the next one that is shown, which is the same place.
    /// </summary>
    (int Row, int Column, double Left, double Top)? Begins(Worksheet sheet, SheetDrawing drawing)
    {
        if (drawing.From is not { } said)
            return null;
        var (first, cell) = (Within(sheet, said), Within(sheet, said with { Left = double.MaxValue, Top = double.MaxValue }));
        var end = drawing.Placement == DrawingPlacement.MoveAndSize && drawing.To is { } to ? Within(sheet, to) : (Row: Grid.Rows - 1, Column: Grid.Columns - 1, Left: 1.0, Top: 1.0);
        if (Shown(first.Row, first.Top, cell.Top, (end.Row, end.Top), sheet.IsRowHidden) is { } down && Shown(first.Column, first.Left, cell.Left, (end.Column, end.Left), sheet.IsColumnHidden) is { } across)
            first = (down.At, across.At, across.Into, down.Into);
        if (drawing.Rotation % 180 == 0)
            return first;
        // One that is turned begins where its outline does, which reaches beyond the box it is measured by, over hidden cells before it perhaps.
        var (sine, cosine) = Math.SinCos(drawing.Rotation * Math.PI / 180);
        var (width, height) = ObjectFrame.Lies(drawing.Rotation) ? (drawing.Height, drawing.Width) : (drawing.Width, drawing.Height);
        var aside = (width - Math.Abs(drawing.Width * cosine) - Math.Abs(drawing.Height * sine)) / 2;
        var above = (height - Math.Abs(drawing.Width * sine) - Math.Abs(drawing.Height * cosine)) / 2;
        return Reached(Measured(sheet), (first.Row, first.Column), first.Left + aside, first.Top + above) is { } outline
            && (Between(outline.Row, first.Row, sheet.IsRowHidden) || Between(outline.Column, first.Column, sheet.IsColumnHidden)) ? (outline.Row, outline.Column, outline.Left - aside, outline.Top - above) : first;

        static bool Between(int one, int other, Func<int, bool> hidden)
        {
            for (var at = Math.Min(one, other); at < Math.Max(one, other); at++)
            {
                if (hidden(at))
                    return true;
            }
            return false;
        }

        static (int At, double Into)? Shown(int at, double into, double size, (int At, double Into) end, Func<int, bool> hidden)
        {
            // The end of a row is where the next one begins: if that is hidden, so is what stands there.
            if (!hidden(at) && (at >= end.At || into < size - 0.1 || !hidden(at + 1)))
                return (at, into);
            for (at++; at < end.At && hidden(at); at++) { }
            return at < end.At || at == end.At && end.Into > 0 && !hidden(at) ? (at, 0) : null;
        }
    }

    /// <summary>The columns and rows of the sheet asked for last.</summary>
    (Worksheet? Sheet, DrawingEdits.Geometry? Cells) measured;

    DrawingEdits.Geometry Measured(Worksheet sheet)
    {
        if (measured.Sheet != sheet)
            measured = (sheet, DrawingEdits.Geometry.Of(sheet));
        return measured.Cells!;
    }

    /// <summary>Whether a drawing moves with the cell it begins in.</summary>
    static bool Hangs(SheetDrawing drawing) => drawing.From != null && drawing.Placement != DrawingPlacement.Fixed;

    /// <param name="over">How many drawings of the sheet lie below it.</param>
    void Draw(Xlsb.Markup to, Worksheet sheet, SheetDrawing drawing, int over)
    {
        // A drawing measures from the corner of the cell it hangs on; an object lying more across than along by the box it stands in then.
        var fastened = Hangs(drawing);
        var first = fastened ? Begins(sheet, drawing) : null;
        var (left, top) = first is { } from ? (from.Left, from.Top) : (drawing.Left, drawing.Top);
        var (width, height, turned) = (drawing.Width, drawing.Height, drawing.Rotation);
        // The chart of a sheet of its own fills the page it prints on.
        if (!sheet.HasCells && drawing.Kind == DrawingKind.Chart && Room(sheet) is ( > 36, > 36) room)
            (width, height) = room;
        var aside = fastened && ObjectFrame.Lies(turned) ? (width - height) / 2 : 0;
        (left, top) = (left - aside, top + aside);
        IEnumerable<XElement> made = drawing.Kind switch
        {
            // The kinds of charts OpenDocument has no words for are shown by a picture, as in presentations.
            _ when controls.TryGetValue((sheet, over), out var control) => [Placed(drawing, control, left, top)],
            // They are worked in, which another program could not do.
            DrawingKind.Slicer or DrawingKind.Timeline => [],
            DrawingKind.Embedded or DrawingKind.ActiveX => Shown(drawing, left, top),
            _ when drawing.Kept != null => Shown(drawing, left, top),
            _ => Shaped(sheet, drawing, left, top, width, height),
        };
        var number = marks?.Of(sheet, drawing.ShapeId);
        foreach (var element in made)
        {
            var stands = element.Name == Drawn("a") ? element.Elements().First() : element;
            stands.SetAttributeValue(Drawn("z-index"), over);
            if (number != null && stands.Attribute(OdfMarks.Number) == null)
                stands.SetAttributeValue(OdfMarks.Number, number);
            if (told != null && first is { } cell)
                stands.Add(new XAttribute(OdsTold.Row, cell.Row), new XAttribute(OdsTold.Column, cell.Column));
            if (fastened && drawing.Placement == DrawingPlacement.MoveAndSize && Ends(sheet, drawing, stands) is { } end)
            {
                stands.Add(new XAttribute(OdfNs.Table + "end-cell-address", OdsFormulaWriter.Address(sheet, new RangeRef(end.Row, end.Column, end.Row, end.Column))),
                    new XAttribute(OdfNs.Table + "end-x", Points(end.Left)), new XAttribute(OdfNs.Table + "end-y", Points(end.Top)));
            }
            to.Raw(Bare(element));
        }
    }

    IEnumerable<XElement> Shaped(Worksheet sheet, SheetDrawing drawing, double left, double top, double width, double height)
    {
        var (writer, page, drawings) = PageOf(sheet, drawing.Part);
        var made = Made(width, height);
        // Of a line or a group LibreOffice takes off what lies over hidden cells, whatever the file says of where it ends.
        if (made.Count > 0 && !made.All(OdsReader.Boxed) && Hidden(sheet, drawing) is (( > 0, _) or (_, > 0)) and var (wide, high))
            made = Made(width + wide, height + high);
        // What only another program can draw is shown by the picture that is kept of it.
        return made.Count > 0 ? made : Shown(drawing, left, top);

        List<XElement> Made(double width, double height)
        {
            var shape = SheetDrawings.AsSlide(LinkedTexts.Shown(drawing.Markup, sheet), left, top, width, height);
            drawings.Live(shape, all: true);
            if (marks != null)
            {
                foreach (var named in shape.Descendants().Where(e => e.Name.LocalName == "cNvPr").ToList())
                    named.Parent?.Parent?.SetAttributeValue(OdfMarks.Number, marks.Of(sheet, (string?)named.Attribute("id") ?? ""));
            }
            return writer.Shapes([shape], page);
        }
    }

    /// <summary>The widths and heights of the hidden columns and rows that a drawing lies over, which goes with its cells.</summary>
    (double Wide, double High) Hidden(Worksheet sheet, SheetDrawing drawing)
    {
        if (drawing.Placement != DrawingPlacement.MoveAndSize || drawing.Rotation != 0 || Begins(sheet, drawing) is not { } from || drawing.To is not { } to)
            return default;
        var (wide, high) = (0.0, 0.0);
        for (var c = from.Column + 1; c < to.Column; c++)
            wide += sheet.IsColumnHidden(c) ? sheet.OwnPixels(c) * 0.75 : 0;
        for (var r = from.Row + 1; r < to.Row; r++)
            high += sheet.IsRowHidden(r) ? OdsReader.OwnHeight(sheet, r) : 0;
        return (wide, high);
    }

    /// <summary>An object of another program: the picture that is kept of it, and before it the object itself.</summary>
    IEnumerable<XElement> Shown(SheetDrawing drawing, double left, double top)
    {
        if (drawing.Picture is not { Length: > 8 } bytes)
            return [];
        // The object itself stands before the picture that shows it.
        var held = drawing.Kind == DrawingKind.Embedded && drawing.Kept is { Link: { External: false } link } && book.Package.Exists(link.Target)
            ? PageOf(drawing.Sheet, drawing.Part).Writer.Embedded(link.Target, drawing.Embedded!.ProgramId) : null;
        return [Framed(drawing, left, top, held, new XElement(Drawn("image"), OdfOutput.Link(output.Picture(bytes))))];
    }

    XElement Framed(SheetDrawing drawing, double left, double top, params XElement?[] content)
    {
        const double Emu = OdfUnits.EmuPerPoint;
        var style = output.Styles.Style("graphic", new XElement(OdfNs.Style + "graphic-properties", new XAttribute(Drawn("stroke"), "none"), new XAttribute(Drawn("fill"), "none")));
        return new XElement(Drawn("frame"), new XAttribute(Drawn("name"), Clean(drawing.Name)), new XAttribute(Drawn("style-name"), style),
            OdfShapeWriter.Place((left * Emu, top * Emu, drawing.Width * Emu, drawing.Height * Emu), drawing.Rotation), content,
            drawing.Description is { Length: > 0 } words ? new XElement(OdfNs.Svg + "desc", Clean(words)) : null);
    }

    /// <summary>An element's markup for a part whose root declares the prefixes all programs use.</summary>
    static string Bare(XElement element)
    {
        var root = new XElement("x", OdfNs.Usual.Select(u => new XAttribute(XNamespace.Xmlns + u.Prefix, u.Name.NamespaceName)), element);
        var text = root.ToString(SaveOptions.DisableFormatting);
        return text[(text.IndexOf('>') + 1)..text.LastIndexOf('<')];
    }
}
