using System.Runtime.CompilerServices;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Pptx.SmartArt;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.IO;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The parts of a SmartArt diagram on a sheet (ECMA-376 Part 1, 14.2.3 to 14.2.6): its data, layout, QuickStyle and colors,
/// which its frame names, and the shapes it is shown with, which the data names by a relationship of the sheet's drawing.
/// </summary>
sealed class DiagramParts
{
    static readonly XNamespace R = RangeEditor.RelationshipsNamespace;
    static readonly XNamespace Dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    static readonly XNamespace Dsp = "http://schemas.microsoft.com/office/drawing/2008/diagram";
    const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagram", Contents = "application/vnd.openxmlformats-officedocument.drawingml.diagram";
    const string DrawingRelationship = "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing", DrawingContents = "application/vnd.ms-office.drawingml.diagramDrawing+xml";

    /// <summary>The parts a frame names: the attribute, the relationship's and the content's kind, and what the part is called.</summary>
    static readonly (string Attribute, string Relationship, string Content, string Name)[] kinds =
        [("dm", "Data", "Data", "data"), ("lo", "Layout", "Layout", "layout"), ("qs", "QuickStyle", "Style", "quickStyle"), ("cs", "Colors", "Colors", "colors")];

    /// <summary>The diagrams read, by the document of their data: they hold as long as that does.</summary>
    static readonly ConditionalWeakTable<XDocument, DiagramParts> known = [];

    readonly Workbook book;
    readonly string part;

    /// <summary>The names of the four parts in the order of <see cref="kinds"/>, null where the frame names none.</summary>
    readonly string?[] names;
    readonly XDocument?[] documents;
    string? drawing;
    int holds;
    Func<(double Width, double Height)>? waits;

    DiagramParts(Workbook book, string part, string?[] names, XDocument?[] documents, string? drawing, Diagram diagram) =>
        (this.book, this.part, this.names, this.documents, this.drawing, Diagram) = (book, part, names, documents, drawing, diagram);

    public Diagram Diagram { get; }

    /// <summary>What a frame names the parts of its diagram by; null where it holds none.</summary>
    public static XElement? Names(XElement shape) => shape.Descendants(Dgm + "relIds").FirstOrDefault();

    /// <summary>The diagram of a frame in a drawing; null for one that is damaged.</summary>
    public static DiagramParts? Read(Workbook book, string part, XElement shape)
    {
        if (Names(shape) is not { } said)
            return null;
        string?[] names = [.. kinds.Select(k => (string?)said.Attribute(R + k.Attribute) is { } id && book.Package.Relationship(part, id) is { External: false } link && book.Package.Exists(link.Target) ? link.Target : null)];
        XDocument?[] documents = [.. names.Select(n => n == null ? null : book.Parts.Find(n))];
        if (documents is not [{ Root: { } data } first, { Root: { } layout }, var style, var colors])
            return null;
        if (known.TryGetValue(first, out var there) && there.part == part && there.documents.SequenceEqual(documents))
            return there;
        var drawing = SavedDrawing(book.Package, part, data);
        var diagram = new Diagram(data, layout, colors?.Root, style?.Root, drawing == null ? null : book.Parts.Find(drawing)?.Root)
        {
            Language = Language(book), PictureSize = id => book.Package.Relationship(names[0]!, id) is { External: false } link && book.Package.Exists(link.Target) ? Worksheet.PictureSize(book.Package.ReadBytes(link.Target)) : null,
        };
        var made = new DiagramParts(book, part, names, documents, drawing, diagram);
        known.AddOrUpdate(first, made);
        return made;
    }

    static string Language(Workbook book) => book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "de-DE" : "en-US";

    /// <summary>The part of the shapes the data of a diagram names; null where there is none.</summary>
    static string? SavedDrawing(OpcPackage package, string part, XElement data) =>
        Naming(data) is { } id && package.Relationship(part, id.Value) is { External: false } link && package.Exists(link.Target) ? link.Target : null;

    static XAttribute? Naming(XElement data) => data.Element(Dgm + "extLst")?.Descendants(Dsp + "dataModelExt").Attributes("relId").FirstOrDefault();

    /// <summary>The relationships of a drawing by which the data of the diagrams among some elements names their shapes.</summary>
    public static IEnumerable<string> Drawings(Workbook book, string part, IEnumerable<XElement> elements) => elements.SelectMany(e => e.DescendantsAndSelf(Dgm + "relIds"))
        .Select(names => (string?)names.Attribute(R + "dm") is { } id && book.Package.Relationship(part, id) is { External: false } link && book.Parts.Find(link.Target)?.Root is { } data ? Naming(data)?.Value : null).OfType<string>();

    /// <summary>Gives the copies of diagrams shapes of their own, which their data names by a relationship of the drawing they were copied from.</summary>
    /// <param name="package">The workbook's package.</param>
    /// <param name="source">The drawing they come from.</param>
    /// <param name="part">The drawing they are in.</param>
    /// <param name="copy">What was copied, with the parts it names by now.</param>
    public static void Separate(OpcPackage package, string source, string part, XElement copy)
    {
        foreach (var names in copy.DescendantsAndSelf(Dgm + "relIds"))
        {
            if ((string?)names.Attribute(R + "dm") is not { } id || package.Relationship(part, id) is not { External: false } link || !package.Exists(link.Target))
                continue;
            var data = package.ReadXml(link.Target);
            if (Naming(data.Root!) is not { } naming || ObjectCopies.Related(package, source, part, naming.Value) is not { } own)
                continue;
            naming.Value = own;
            package.Replace(link.Target, PackageParts.Bytes(data));
        }
    }

    /// <summary>Makes the parts of a new diagram and gives its frame for the drawing.</summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="part">Its drawing.</param>
    /// <param name="diagram">The diagram.</param>
    /// <param name="number">The object's number.</param>
    /// <param name="name">Its name.</param>
    /// <param name="width">Its width in points.</param>
    /// <param name="height">Its height.</param>
    public static XElement Make(Worksheet sheet, string part, Diagram diagram, int number, string name, double width, double height)
    {
        var (book, package) = (sheet.Workbook, sheet.Workbook.Package);
        XElement?[] roots = [diagram.Data, diagram.Layout, diagram.Style, diagram.Colors];
        var names = new XElement(Dgm + "relIds", new XAttribute(XNamespace.Xmlns + "dgm", Dgm.NamespaceName), new XAttribute(XNamespace.Xmlns + "r", R.NamespaceName));
        var made = new string?[kinds.Length];
        for (var i = 0; i < kinds.Length; i++)
        {
            made[i] = SheetParts.Free(package, $"/xl/diagrams/{kinds[i].Name}", ".xml");
            names.SetAttributeValue(R + kinds[i].Attribute, SheetParts.Add(package, part, made[i]!, i == 0 ? [] : PackageParts.Bytes(new XDocument(roots[i])), Relationships + kinds[i].Relationship, Contents + kinds[i].Content + "+xml"));
        }
        var drawing = SheetParts.Free(package, "/xl/diagrams/drawing", ".xml");
        diagram.Arrange(width, height, book.DrawingColors, SheetDrawings.Of(sheet, part).Measure(), SheetParts.Add(package, part, drawing, [], DrawingRelationship, DrawingContents));
        package.Replace(made[0]!, PackageParts.Bytes(new XDocument(diagram.Data)));
        package.Replace(drawing, PackageParts.Bytes(new XDocument(diagram.Drawing)));
        XNamespace xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement Corner(string kind, string x, string y) => new(a + kind, new XAttribute(x, 0), new XAttribute(y, 0));
        return new XElement(xdr + "graphicFrame", new XAttribute("macro", ""),
            new XElement(xdr + "nvGraphicFramePr", new XElement(xdr + "cNvPr", new XAttribute("id", number), new XAttribute("name", name)), new XElement(xdr + "cNvGraphicFramePr")),
            new XElement(xdr + "xfrm", Corner("off", "x", "y"), Corner("ext", "cx", "cy")),
            new XElement(a + "graphic", new XElement(a + "graphicData", new XAttribute("uri", Dgm.NamespaceName), names)));
    }

    // ---- Changes

    /// <summary>Lets the arranging wait until what this gives is disposed of, so that many changes need it once.</summary>
    public IDisposable Hold(Func<(double Width, double Height)> size)
    {
        holds++;
        return new Held(this);
    }

    sealed class Held(DiagramParts parts) : IDisposable
    {
        bool gone;

        public void Dispose()
        {
            if (gone)
                return;
            gone = true;
            if (--parts.holds == 0 && parts.waits is { } size)
                parts.Arrange(size);
        }
    }

    /// <summary>Lays the diagram out anew and saves it.</summary>
    /// <param name="size">Gives its size in points.</param>
    public void Arrange(Func<(double Width, double Height)> size)
    {
        if (holds > 0)
        {
            waits = size;
            return;
        }
        waits = null;
        var package = book.Package;
        var (width, height) = size();
        string? id = null;
        if (drawing == null)
        {
            drawing = SheetParts.Free(package, "/xl/diagrams/drawing", ".xml");
            id = SheetParts.Add(package, part, drawing, [], DrawingRelationship, DrawingContents);
        }
        Diagram.Arrange(width, height, book.DrawingColors, SheetDrawings.Of(book.Sheets[0], part).Measure(), id);
        XElement?[] roots = [Diagram.Data, Diagram.Layout, Diagram.Style, Diagram.Colors];
        for (var i = 0; i < roots.Length; i++)
        {
            if (names[i] == null || documents[i] is not { } document || i > 0 && document.Root == roots[i])
                continue;
            if (document.Root != roots[i])
                document.Root!.ReplaceWith(roots[i]);
            book.Parts.Write(names[i]!, document);
        }
        Picture(package);
        package.Replace(drawing, PackageParts.Bytes(new XDocument(Diagram.Drawing)));
        book.Parts.Renewed();
    }

    /// <summary>The size the shapes were laid out for before the diagram was left without room.</summary>
    (long Width, long Height)? laid;

    /// <summary>Lays the diagram out for the size its cells give it now; where they leave it no room, its shapes stay as they are.</summary>
    /// <param name="was">The size it had, in EMUs.</param>
    /// <param name="size">The one it has now.</param>
    public void Fit((long Width, long Height) was, (long Width, long Height) size)
    {
        if (was is { Width: > 0, Height: > 0 })
            laid = was;
        if (size is not { Width: > 0, Height: > 0 } || size == laid)
            return;
        laid = size;
        Arrange(() => (size.Width / 12700.0, size.Height / 12700.0));
    }

    /// <summary>The shapes name the pictures of the data by the same relationships.</summary>
    void Picture(OpcPackage package)
    {
        var (source, target) = (names[0]!, drawing!);
        var wanted = package.Relationships(source).Where(r => r.Is("image") || r.Is("hyperlink")).ToDictionary(r => r.Id, StringComparer.Ordinal);
        var had = package.Relationships(target).ToList();
        if (had.Count == wanted.Count && had.TrueForAll(r => wanted.TryGetValue(r.Id, out var same) && same.Target == r.Target))
            return;
        var gone = had.Where(r => !r.External && !wanted.Values.Any(w => w.Target == r.Target)).ToList();
        foreach (var link in gone)
            SheetParts.Remove(package, target, link);
        XNamespace ns = "http://schemas.openxmlformats.org/package/2006/relationships";
        var made = new XDocument(new XElement(ns + "Relationships", wanted.Values.Select(r => new XElement(ns + "Relationship", new XAttribute("Id", r.Id), new XAttribute("Type", r.Type),
            new XAttribute("Target", r.External ? r.Target : SheetParts.Relative(target, r.Target)), r.External ? new XAttribute("TargetMode", "External") : null))));
        if (wanted.Count > 0)
            package.Replace(OpcPackage.RelationshipsPart(target), PackageParts.Bytes(made));
        else if (package.Exists(OpcPackage.RelationshipsPart(target)))
            package.Remove(OpcPackage.RelationshipsPart(target));
    }

    /// <summary>The part whose relationships name the pictures of the points.</summary>
    public string DataPart => names[0]!;

    /// <summary>A change went wrong: what was changed by then is not kept.</summary>
    public void Forget() => book.Parts.Forget(names[0]!);
}
