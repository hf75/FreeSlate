using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Shapes;

/// <summary>
/// What the shapes drawn in a chart stand on (c:userShapes, ECMA-376 Part 1, 21.2.2.223 and 21.3): a sheet without cells that no workbook lists, as large as the chart. The file says of each shape at which
/// parts of the chart's width and height it begins and ends, so that it grows with the chart, or where it begins and how large it is. All else of it is said as of a shape on a sheet, in names of another
/// namespace: while somebody works with them the shapes have the names of those on sheets (<see cref="Enter"/>), and the names of the file again when it is written (<see cref="Leave"/>). Measured with Excel
/// 16 in artifacts of its own: shapes, text boxes, lines, pictures and groups in charts among cells and on sheets of their own.
/// </summary>
sealed class ChartCanvas
{
    static readonly XNamespace Xdr = DrawingMarkup.DrawingNamespace, Cdr = "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing", C = ChartMarkup.C, A = ChartMarkup.A;
    const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", Relation = "chartUserShapes";
    const string Content = "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml";

    /// <summary>How far in from the chart's corner macros begin to count, in EMU: four points, as for all pieces of a chart.</summary>
    public const long Told = 4 * 12700;

    ChartCanvas(SheetDrawing chart, long inset)
    {
        (Chart, Inset) = (chart, inset);
        Sheet = new Worksheet(this);
    }

    /// <summary>The object on a sheet that the chart is.</summary>
    public SheetDrawing Chart { get; }

    /// <summary>How far in from the chart's corner places are counted, in EMU.</summary>
    public long Inset { get; }

    /// <summary>The sheet the shapes stand on.</summary>
    public Worksheet Sheet { get; }

    /// <summary>The sheet of a chart's shapes: the same one as long as the chart is the same.</summary>
    public static Worksheet Of(SheetDrawing chart, long inset = 0)
    {
        var known = chart.Sheet.Workbook.Canvases;
        var key = (chart.ChartPart ?? throw new InvalidOperationException("The chart was deleted."), inset);
        if (!known.TryGetValue(key, out var canvas) || !canvas.Chart.IsSame(chart))
            known[key] = canvas = new ChartCanvas(chart, inset);
        return canvas.Sheet;
    }

    /// <summary>Whether the chart is still there.</summary>
    public bool IsThere
    {
        get
        {
            try
            {
                return Chart.Sheet.Index >= 0 && Chart.ChartPart != null;
            }
            catch (InvalidOperationException)
            {
                return false;
            }
        }
    }

    // ---- The part

    static Relationship? Link(OpcPackage package, string chart) => package.FirstRelationship(chart, Relation) is { External: false } link && package.Exists(link.Target) ? link : null;

    /// <summary>The part of the shapes; null for a chart without any.</summary>
    public string? Part => Chart.ChartPart is { } chart ? Link(Chart.Sheet.Workbook.Package, chart)?.Target : null;

    /// <summary>The parts of the shapes in the charts on a sheet.</summary>
    public static IEnumerable<string> Parts(Worksheet sheet)
    {
        var package = sheet.Workbook.Package;
        return sheet.DrawingPart is not { } drawing ? []
            : package.Relationships(drawing).Where(r => !r.External && r.Is("chart") && package.Exists(r.Target)).Select(r => Link(package, r.Target)?.Target).OfType<string>();
    }

    /// <summary>The parts of the shapes in all charts of a workbook, each with the sheet the chart is on.</summary>
    public static IEnumerable<(string Part, Worksheet Sheet)> Parts(Workbook book) => book.Sheets.SelectMany(s => Parts(s).Select(p => (p, s)));

    /// <summary>The part of the shapes, made where the chart has none.</summary>
    /// <exception cref="InvalidOperationException">A chart of a newer kind, whose part has no place for shapes.</exception>
    public string Make()
    {
        if (Part is { } part)
            return part;
        var chart = Chart.Chart ?? throw new InvalidOperationException("The chart was deleted.");
        chart.Classic("shapes");
        var package = Chart.Sheet.Workbook.Package;
        part = SheetParts.Free(package, "/xl/drawings/drawing", ".xml");
        var id = SheetParts.Add(package, chart.Part, part, Encoding.UTF8.GetBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<c:userShapes xmlns:c=\"{ChartMarkup.C}\"/>"), Relationships + "/" + Relation, Content);
        chart.Change(() => ChartXml.Put(chart.Root, new XElement(C + "userShapes", new XAttribute(XName.Get("id", Relationships), id)), ChartXml.Space));
        return part;
    }

    /// <summary>Takes the part of the shapes away, with what it alone names: the last of them went.</summary>
    public void Remove()
    {
        if (Chart.Chart is not { } chart || Link(Chart.Sheet.Workbook.Package, chart.Part) is not { } link)
            return;
        chart.Change(() => chart.Root.Elements(C + "userShapes").Remove());
        SheetParts.Remove(Chart.Sheet.Workbook.Package, chart.Part, link);
    }

    // ---- The names

    static bool IsShapes(XElement? root) => root != null && root.Name == C + "userShapes";

    /// <summary>Gives the shapes of a chart the names those of sheets have; another part stays as it is.</summary>
    public static void Enter(XDocument document)
    {
        if (!IsShapes(document.Root))
            return;
        foreach (var element in document.Root!.Descendants().Where(e => e.Name.Namespace == Cdr))
            element.Name = Xdr + element.Name.LocalName;
    }

    /// <summary>The part as the file has it: the shapes of a chart in names of their own, and without what is said on sheets only; another part is itself.</summary>
    public static XDocument Leave(XDocument document)
    {
        if (!IsShapes(document.Root))
            return document;
        var made = new XDocument(document);
        var root = made.Root!;
        root.Descendants(Xdr + "clientData").ToList().ForEach(e => e.Remove());
        foreach (var element in root.Descendants().Where(e => e.Name.Namespace == Xdr))
            element.Name = Cdr + element.Name.LocalName;
        root.DescendantsAndSelf().Attributes().Where(a => a.IsNamespaceDeclaration && a.Value == Xdr.NamespaceName).Remove();
        foreach (var (prefix, name) in new[] { ("a", A), ("r", XNamespace.Get(Relationships)), ("cdr", Cdr) })
        {
            if (root.GetNamespaceOfPrefix(prefix) == null)
                root.Add(new XAttribute(XNamespace.Xmlns + prefix, name.NamespaceName));
        }
        return made;
    }

    // ---- The places

    static double Number(XElement? element, string name) => double.TryParse(element?.Element(Xdr + name)?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && double.IsFinite(value) ? value : 0;

    /// <summary>Where an anchor has its shape, in EMU from the chart's corner.</summary>
    public (long X, long Y, long Width, long Height) Box(XElement anchor)
    {
        var (width, height) = Chart.Extent;
        long Across(double part) => (long)Math.Round(part * width);
        long Down(double part) => (long)Math.Round(part * height);
        var from = anchor.Element(Xdr + "from");
        var (x, y) = (Across(Number(from, "x")), Down(Number(from, "y")));
        if (anchor.Element(Xdr + "to") is { } to)
            return (x, y, Math.Max(0, Across(Number(to, "x")) - x), Math.Max(0, Down(Number(to, "y")) - y));
        var ext = anchor.Element(Xdr + "ext");
        return (x, y, (long)Math.Max(0, SheetSections.Number(ext, "cx") ?? 0), (long)Math.Max(0, SheetSections.Number(ext, "cy") ?? 0));
    }

    /// <summary>A box as it can lie in the chart: no larger than that, and not beyond its edges (measured: in a chart 300 points wide one of 50 put at 280 comes to lie at 246, four points less than there is room).</summary>
    public (long X, long Y, long Width, long Height) Held((long X, long Y, long Width, long Height) box)
    {
        var (width, height) = Chart.Extent;
        var (w, h) = (Math.Min(box.Width, width), Math.Min(box.Height, height));
        return (Math.Clamp(box.X, 0, width - w), Math.Clamp(box.Y, 0, height - h), w, h);
    }

    /// <summary>An anchor that has a shape at a place: by its two corners, or by the first one and its size for one that does not grow with the chart.</summary>
    public XElement Anchor(IEnumerable<XElement> held, (long X, long Y, long Width, long Height) box, DrawingPlacement placement)
    {
        var (width, height) = Chart.Extent;
        // Excel writes five places; with nine every EMU comes back.
        static string Part(long at, long whole) => Math.Round(whole > 0 ? Math.Clamp((double)at / whole, 0, 1) : 0, 9).ToString("0.#########", CultureInfo.InvariantCulture);
        XElement Corner(string name, long x, long y) => new(Xdr + name, new XElement(Xdr + "x", Part(x, width)), new XElement(Xdr + "y", Part(y, height)));
        static string Text(long value) => value.ToString(CultureInfo.InvariantCulture);
        return placement == DrawingPlacement.MoveAndSize
            ? new XElement(Xdr + "relSizeAnchor", Corner("from", box.X, box.Y), Corner("to", box.X + box.Width, box.Y + box.Height), held)
            : new XElement(Xdr + "absSizeAnchor", Corner("from", box.X, box.Y), new XElement(Xdr + "ext", new XAttribute("cx", Text(box.Width)), new XAttribute("cy", Text(box.Height))), held);
    }

    /// <summary>What an anchor holds: its shape, or the alternatives for one.</summary>
    public static IEnumerable<XElement> Held(XElement anchor) => anchor.Elements().Where(e => e.Name.LocalName is not ("from" or "to" or "pos" or "ext" or "clientData"));

    // ---- The looks

    /// <summary>
    /// Gives a new shape the looks one begins with in a chart, which are not all those of one on a sheet (measured): a text box has no fill, no line and no style, the letters of a shape are of the size
    /// Excel gives those that say none, and a text begins at the left.
    /// </summary>
    public static XElement Fresh(XElement made)
    {
        if (made.Element(Xdr + "txBody") is not { } body)
            return made;
        var textBox = SheetSections.Flag(made.Elements().First().Element(Xdr + "cNvSpPr") ?? new XElement("none"), "txBox", false);
        body.Element(A + "bodyPr")!.ReplaceAttributes(new XAttribute("vertOverflow", "clip"), textBox ? new XAttribute("vert", "horz") : null, textBox ? new XAttribute("rtlCol", "0") : null);
        body.Element(A + "bodyPr")!.RemoveNodes();
        body.Descendants(A + "pPr").Remove();
        foreach (var letters in body.Descendants().Where(e => e.Name.LocalName is "rPr" or "endParaRPr"))
            letters.ReplaceAttributes(letters.Attribute("lang"), textBox ? new XAttribute("sz", "1100") : null, new XAttribute("kern", "1200"));
        if (textBox)
        {
            made.Element(Xdr + "style")?.Remove();
            made.Element(Xdr + "spPr")!.Elements().Where(e => e.Name.LocalName is not ("xfrm" or "prstGeom" or "custGeom")).Remove();
        }
        return made;
    }
}
