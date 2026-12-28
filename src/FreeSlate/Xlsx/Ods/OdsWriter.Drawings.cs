using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Odf;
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
    readonly Dictionary<string, (OdfShapeWriter Writer, OdfShapeWriter.Sheet Page)> grounds = new(StringComparer.Ordinal);

    (OdfShapeWriter Writer, OdfShapeWriter.Sheet Page) PageOf(Worksheet sheet, string part)
    {
        if (grounds.TryGetValue(part, out var known))
            return known;
        var (context, renderer) = SheetDrawings.Of(sheet, part).Looks();
        // Shapes are called by names only where lines hold on to some.
        var held = part.Length > 0 ? sheet.Drawings.Where(d => d.Kept == null && d.Kind is DrawingKind.Shape or DrawingKind.Picture or DrawingKind.Connector or DrawingKind.Group).Select(d => d.Markup).ToList() : [];
        var fastened = held.Exists(s => s.Descendants().Any(e => e.Name == Ns.A + "stCxn" || e.Name == Ns.A + "endCxn"));
        var page = new OdfShapeWriter.Sheet(renderer, renderer.Page, part, Held: false, Prefix: fastened ? $"sheet{(grounds.Count + 1).ToString(CultureInfo.InvariantCulture)}_" : null)
        {
            Leads = link => ObjectLinks.Read(book.Package, part, link.Parent) is { } to ? Target(new Hyperlink(default, to.Address, to.Location, to.Tip)) : null,
        };
        var writer = new OdfShapeWriter(output, context);
        if (fastened)
            writer.Know(held.Select(s => SheetDrawings.AsSlide(s)), page);
        return grounds[part] = (writer, page);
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

    /// <summary>Whether a drawing moves with the cell it begins in.</summary>
    static bool Hangs(SheetDrawing drawing) => drawing.From != null && drawing.Placement != DrawingPlacement.Fixed;

    /// <param name="over">How many drawings of the sheet lie below it.</param>
    void Draw(Xlsb.Markup to, Worksheet sheet, SheetDrawing drawing, int over)
    {
        // A drawing measures from the corner of the cell it hangs on; an object lying more across than along by the box it stands in then.
        var fastened = Hangs(drawing);
        var (left, top) = fastened && drawing.From is { } from ? (from.Left, from.Top) : (drawing.Left, drawing.Top);
        var (width, height, turned) = (drawing.Width, drawing.Height, drawing.Rotation);
        var aside = fastened && ObjectFrame.Lies(turned) ? (width - height) / 2 : 0;
        (left, top) = (left - aside, top + aside);
        IEnumerable<XElement> made = drawing.Kind switch
        {
            // The kinds of charts OpenDocument has no words for are shown by a picture, as in presentations.
            DrawingKind.Chart when drawing.Chart is { } chart => Charted(drawing, chart, left, top) ?? Shaped(sheet, drawing, left, top, width, height),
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
            if (told != null && fastened && drawing.From is { } cell)
                stands.Add(new XAttribute(OdsTold.Row, cell.Row), new XAttribute(OdsTold.Column, cell.Column));
            if (fastened && drawing.Placement == DrawingPlacement.MoveAndSize && drawing.To is { } end)
            {
                stands.Add(new XAttribute(OdfNs.Table + "end-cell-address", OdsFormulaWriter.Address(sheet, new RangeRef(end.Row, end.Column, end.Row, end.Column))),
                    new XAttribute(OdfNs.Table + "end-x", Points(end.Left)), new XAttribute(OdfNs.Table + "end-y", Points(end.Top)));
            }
            to.Raw(Bare(element));
        }
    }

    IEnumerable<XElement> Shaped(Worksheet sheet, SheetDrawing drawing, double left, double top, double width, double height)
    {
        var (writer, page) = PageOf(sheet, drawing.Part);
        var shape = SheetDrawings.AsSlide(LinkedTexts.Shown(drawing.Markup, sheet), left, top, width, height);
        if (marks != null)
        {
            foreach (var named in shape.Descendants().Where(e => e.Name.LocalName == "cNvPr").ToList())
                named.Parent?.Parent?.SetAttributeValue(OdfMarks.Number, marks.Of(sheet, (string?)named.Attribute("id") ?? ""));
        }
        var made = writer.Shapes([shape], page);
        // What only another program can draw is shown by the picture that is kept of it.
        return made.Count > 0 ? made : Shown(drawing, left, top);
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

    /// <summary>A chart with the cells it shows; null for a kind OpenDocument does not know.</summary>
    XElement[]? Charted(SheetDrawing drawing, Chart chart, double left, double top)
    {
        if (OdsChartWriter.Write(book, chart, drawing.Width, drawing.Height) is not var (content, named))
            return null;
        var folder = output.NextObject();
        output.Package.Folder(folder + "/", "application/vnd.oasis.opendocument.chart");
        output.Package.Add(folder + "/content.xml", Xml, content);
        output.Package.Add(folder + "/styles.xml", Xml, named);
        return [Framed(drawing, left, top, new XElement(Drawn("object"), OdfOutput.Link("./" + folder)))];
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
