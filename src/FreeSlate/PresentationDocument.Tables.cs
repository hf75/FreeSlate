using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Opc;
using FreeSlate.Pptx;

namespace FreeSlate;

// Tables put on slides (catalog: table.structure, table.styles), as PowerPoint's object model puts them (PowerPoint 365).
public sealed partial class PresentationDocument
{
    /// <summary>How high PowerPoint makes the rows of a new table that is given no height: a line of 18 points with its margins.</summary>
    const double UsualRow = 370840 / Units.EmuPerPoint;

    internal static void Counted(int rows, int columns)
    {
        if (rows is < 1 or > 75 || columns is < 1 or > 75)
            throw new ArgumentOutOfRangeException(nameof(rows), "A new table has 1 to 75 rows and columns, as in PowerPoint.");
    }

    /// <summary>
    /// Puts a table on a slide, over all others, in the style new tables of the presentation have, its first row a head and the others banded. Without a width it takes two thirds of the slide's and stands in its middle;
    /// without a height its rows are as high as a line of text (29.2 points). Into a placeholder a table goes by <see cref="SlideShape.SetTable"/>.
    /// </summary>
    /// <param name="slide">The slide's id.</param>
    /// <param name="rows">1 to 75.</param>
    /// <param name="columns">1 to 75.</param>
    /// <returns>The object on the slide; <see cref="SlideShape.Table"/> is its table.</returns>
    public SlideShape AddTable(uint slide, int rows, int columns, double? left = null, double? top = null, double? width = null, double? height = null)
    {
        Counted(rows, columns);
        // Measured: a frame two thirds as wide as the slide in the middle, as high as that of a chart, whatever the number of its rows.
        var (across, down) = (context.SlideWidth / Units.EmuPerPoint, context.SlideHeight / Units.EmuPerPoint);
        var wide = width ?? across * 2 / 3;
        var box = Box(left ?? (across - wide) / 2, top ?? (down - UsualHeight(across * 2 / 3, down)) / 2, wide, height ?? rows * UsualRow);
        return Added(slide, "Table", (edit, id, name) => Frame(id, name, box, new XElement(Ns.P + "nvPr"), NewTable(edit, rows, columns, wide, height)));
    }

    internal static XElement Frame(uint id, string name, (long X, long Y, long Width, long Height) box, XElement application, XElement held, string uri = "http://schemas.openxmlformats.org/drawingml/2006/table") =>
        new(Ns.P + "graphicFrame",
            new XElement(Ns.P + "nvGraphicFramePr", new XElement(Ns.P + "cNvPr", new XAttribute("id", id), new XAttribute("name", name)),
                new XElement(Ns.P + "cNvGraphicFramePr", new XElement(Ns.A + "graphicFrameLocks", new XAttribute("noGrp", 1))), application),
            new XElement(Ns.P + "xfrm", new XElement(Ns.A + "off", new XAttribute("x", box.X), new XAttribute("y", box.Y)), new XElement(Ns.A + "ext", new XAttribute("cx", box.Width), new XAttribute("cy", box.Height))),
            new XElement(Ns.A + "graphic", new XElement(Ns.A + "graphicData", new XAttribute("uri", uri), held)));

    /// <summary>How high the frame of a new chart, diagram or table is that is told only its width: two thirds of it, and where the slide has no room for that four ninths of the slide (measured on slides of six sizes).</summary>
    static double UsualHeight(double width, double slide) => width * 2 / 3 is var high && high <= slide ? high : slide * 4 / 9;

    /// <summary>A new table in the style the presentation has for new ones.</summary>
    internal XElement NewTable(Edit edit, int rows, int columns, double width, double? height)
    {
        var part = TableStyles(edit);
        var usual = (string?)edit.Root(part).Attribute("def");
        var style = usual != null && BuiltInTableStyles.Find(usual) != null ? usual : BuiltInTableStyles.Usual;
        Describe(edit, style);
        return TableGrid.Made([.. Enumerable.Repeat(width / columns, columns)], [.. Enumerable.Repeat((height ?? rows * UsualRow) / rows, rows)], style);
    }

    /// <summary>The part that holds the table styles of the presentation, made where there is none.</summary>
    string TableStyles(Edit edit)
    {
        const string Type = SlideList.OfficeRelationships + "/tableStyles";
        if (edit.Relationships(context.PresentationPart).FirstOrDefault(r => r.Type == Type && !r.External && edit.Exists(r.Target)) is { } known)
            return known.Target;
        var folder = context.PresentationPart[..(context.PresentationPart.LastIndexOf('/') + 1)];
        var name = folder + "tableStyles.xml";
        var made = edit.Add(name, "application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml",
            new XElement(Ns.A + "tblStyleLst", new XAttribute(XNamespace.Xmlns + "a", Ns.A.NamespaceName), new XAttribute("def", BuiltInTableStyles.Usual)));
        edit.Relate(context.PresentationPart, Type, made);
        return made;
    }

    /// <summary>Writes a style's definition into the presentation, where it is not yet, as PowerPoint does for every style its tables have: programs that do not know the gallery draw them after it.</summary>
    internal void Describe(Edit edit, string style)
    {
        if (BuiltInTableStyles.Find(style) is not { } definition)
            return;
        var root = edit.Root(TableStyles(edit));
        if (!root.Elements(Ns.A + "tblStyle").Any(s => string.Equals((string?)s.Attribute("styleId"), style, StringComparison.OrdinalIgnoreCase)))
            root.Add(new XElement(definition));
    }

    /// <summary>The name the presentation gives a table style of its own.</summary>
    internal string? TableStyleName(string id) =>
        package.FirstRelationship(context.PresentationPart, "tableStyles") is { External: false } link && package.Exists(link.Target)
            ? (string?)context.Load(link.Target).Root?.Elements(Ns.A + "tblStyle").FirstOrDefault(s => string.Equals((string?)s.Attribute("styleId"), id, StringComparison.OrdinalIgnoreCase))?.Attribute("styleName") : null;

    /// <summary>The paragraphs of a table's cell by their ids.</summary>
    internal IReadOnlyList<int> ParagraphsOf(uint slide, uint shape, (int Row, int Column) cell) => [.. AnyOf(slide).Bodies.Where(b => b.Shape == shape && b.Cell == cell).SelectMany(b => b.Paragraphs)];

    /// <summary>The sizes of a table's columns and rows on a slide in points as it is drawn, and how high its rows have to be for the texts of merged cells.</summary>
    internal (double[] Columns, double[] Own, double[] Rows)? SizesOf(uint slide, XElement table) => new SlideRenderer(At(slide), paint).Tables.Sizes(table);
}

// Tables among the objects of a slide.
public sealed partial class SlideShape
{
    internal XElement? TableElement => Element is { Name.LocalName: "graphicFrame" } frame ? frame.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData")?.Element(Ns.A + "tbl") : null;

    /// <summary>The table the object is; null for anything else.</summary>
    public SlideTable? Table => TableElement != null ? new SlideTable(this) : null;

    internal (double[] Columns, double[] Own, double[] Rows)? TableSizes => TableElement is { } table ? deck.SizesOf(Slide, table) : null;

    /// <summary>Says how large the object is, without anything else.</summary>
    internal void Extend(double width, double height)
    {
        foreach (var size in Twins.Select(t => t.Element(Ns.P + "xfrm")?.Element(Ns.A + "ext")).OfType<XElement>())
        {
            size.SetAttributeValue("cx", (long)Math.Round(width * Units.EmuPerPoint));
            size.SetAttributeValue("cy", (long)Math.Round(height * Units.EmuPerPoint));
        }
    }

    /// <summary>Puts a new table into an empty placeholder for tables or for anything, as wide as the place, its rows as high as a line of text; the object is the table from then on.</summary>
    /// <param name="rows">1 to 75.</param>
    /// <param name="columns">1 to 75.</param>
    /// <exception cref="InvalidOperationException">It is no empty placeholder that takes a table.</exception>
    public SlideTable SetTable(int rows, int columns)
    {
        PresentationDocument.Counted(rows, columns);
        deck.Edited(edit =>
        {
            Vacant(PlaceholderKind.Table, "table");
            var frame = Frame;
            Become(deck.NewTable(edit, rows, columns, frame.Width / Units.EmuPerPoint, null), "http://schemas.openxmlformats.org/drawingml/2006/table");
            Table!.Settle();
        });
        return Table!;
    }

    /// <summary>Whether the object is an empty placeholder that takes something of a kind.</summary>
    void Vacant(PlaceholderKind kind, string what)
    {
        if (Placeholder is not (PlaceholderKind.Content or PlaceholderKind.Body) && Placeholder != kind || !string.IsNullOrEmpty(Text) || Element.Name.LocalName != "sp")
            throw new InvalidOperationException($"A {what} goes into an empty placeholder for one, or for anything.");
    }

    /// <summary>Has the placeholder hold something in a frame of its size; it stays the placeholder it was.</summary>
    void Become(XElement held, string uri)
    {
        var (element, frame) = (Element, Frame);
        var said = element.Elements().First();
        var into = PresentationDocument.Frame(Id, Name, ((long)Math.Round(frame.X), (long)Math.Round(frame.Y), (long)Math.Round(frame.Width), (long)Math.Round(frame.Height)), new XElement(said.Element(Ns.P + "nvPr")!), held, uri);
        into.Descendants(Ns.P + "cNvPr").First().ReplaceWith(new XElement(Named(element)));
        element.ReplaceWith(into);
    }
}
