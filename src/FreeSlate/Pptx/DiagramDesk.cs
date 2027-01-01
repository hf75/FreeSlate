using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Pptx.SmartArt;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Pptx;

/// <summary>
/// A SmartArt diagram of a slide on the sheet of an empty workbook that has the slide's theme, where what changes diagrams on sheets does the same for it. Its parts (data, layout, colors, QuickStyle, the
/// shapes it is shown with, its pictures) go back into the presentation when the change is made.
/// </summary>
sealed class DiagramDesk : SheetDesk
{
    /// <summary>The attributes by which a frame names the parts, with the kinds of the relationships.</summary>
    static readonly (string Attribute, string Type)[] kinds = [("dm", "diagramData"), ("lo", "diagramLayout"), ("qs", "diagramQuickStyle"), ("cs", "diagramColors")];

    const string DrawingRelationship = "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing";

    static readonly XNamespace Dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram", Dsp = "http://schemas.microsoft.com/office/drawing/2008/diagram";
    static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

    readonly SheetDrawing drawing;

    /// <summary>The bytes the parts were put on the desk with, by the names they have there.</summary>
    readonly Dictionary<string, byte[]> had = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The relationship by which the data names the shapes on the slide; null for a diagram that has none yet.</summary>
    string? shapes;

    DiagramDesk(Workbook book, Func<DiagramDesk, SheetDrawing> put) : base(book) => drawing = put(this);

    public SmartArtDiagram Diagram => drawing.SmartArt ?? throw new InvalidDataException("The diagram is damaged.");

    /// <summary>Has the words of the points lead to a place in the web; gives the id by which their links name it.</summary>
    public string Lead(string address)
    {
        var part = drawing.Sheet.DrawingPart!;
        var names = Book.Parts.Find(part)?.Root?.Descendants(Dgm + "relIds").FirstOrDefault();
        return Lead(Book.Package.Relationship(part, (string?)names?.Attribute(Ns.R + "dm") ?? "")?.Target ?? throw new InvalidDataException("The diagram is damaged."), SlideList.OfficeRelationships + "/hyperlink", address);
    }

    static Workbook Empty(PresentationDocument.Edit edit, string? theme, ChartHost host)
    {
        var book = Workbook.Create();
        book.Culture = edit.Document.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? Culture.DeDE : Culture.EnUS;
        // The letters are measured in the fonts of the slide.
        if (theme != null && book.Package.FirstRelationship(book.Package.FirstRelationship("/", "officeDocument")?.Target ?? "/xl/workbook.xml", "theme") is { External: false } own)
            book.Package.Replace(own.Target, edit.Bytes(theme));
        book.Host = host;
        return book;
    }

    /// <summary>Puts a diagram of a slide on the desk.</summary>
    /// <param name="edit">The change under way.</param>
    /// <param name="slide">The slide's part.</param>
    /// <param name="frame">The diagram's frame.</param>
    /// <param name="width">Its width in points.</param>
    /// <param name="height">Its height.</param>
    /// <param name="theme">The part of the slide's theme.</param>
    /// <param name="host">What the workbook is told of the slide.</param>
    /// <exception cref="InvalidDataException">Parts of the diagram are missing or damaged.</exception>
    public static DiagramDesk Open(PresentationDocument.Edit edit, string slide, XElement frame, double width, double height, string? theme, ChartHost host)
    {
        var book = Empty(edit, theme, host);
        var said = frame.Descendants(Dgm + "relIds").FirstOrDefault() ?? throw new InvalidDataException("The frame names no diagram.");
        return new DiagramDesk(book, d => book.Sheets[0].AddMade("Diagram", 0, 0, Math.Max(width, 1), Math.Max(height, 1), (part, id, name) =>
        {
            var names = new XElement(Dgm + "relIds", new XAttribute(XNamespace.Xmlns + "dgm", Dgm.NamespaceName), new XAttribute(XNamespace.Xmlns + "r", Ns.R.NamespaceName));
            foreach (var (attribute, type) in kinds)
            {
                if (edit.Relationship(slide, (string?)said.Attribute(Ns.R + attribute)) is { External: false } link && edit.Exists(link.Target))
                    names.SetAttributeValue(Ns.R + attribute, SheetParts.Relate(book.Package, part, d.Put(edit, link.Target), link.Type));
                else if (attribute is "dm" or "lo")
                    throw new InvalidDataException("Parts of the diagram are missing.");
            }
            var data = book.Package.Relationship(part, (string)names.Attribute(Ns.R + "dm")!)!.Target;
            // The shapes are named by the data, by a relationship of the slide.
            var root = book.Package.ReadXml(data);
            if (Naming(root.Root!) is { } naming)
            {
                d.shapes = naming.Value;
                if (edit.Relationship(slide, naming.Value) is { External: false } there && edit.Exists(there.Target))
                {
                    naming.Value = SheetParts.Relate(book.Package, part, d.Put(edit, there.Target), DrawingRelationship);
                    book.Package.Replace(data, PackageParts.Bytes(root));
                }
                else
                    d.shapes = null;
            }
            foreach (var mine in d.Names.Values)
                d.had[mine] = book.Package.ReadBytes(mine);
            return Framed(names, id, name);
        }));
    }

    /// <summary>Makes a new diagram.</summary>
    public static DiagramDesk Make(PresentationDocument.Edit edit, string layout, double width, double height, string? theme, ChartHost host)
    {
        var book = Empty(edit, theme, host);
        return new DiagramDesk(book, _ => book.Sheets[0].AddSmartArt(layout, 0, 0, width, height).Drawing);
    }

    static XElement Framed(XElement names, int id, string name) => new(Xdr + "graphicFrame", new XAttribute("macro", ""),
        new XElement(Xdr + "nvGraphicFramePr", new XElement(Xdr + "cNvPr", new XAttribute("id", id), new XAttribute("name", name)), new XElement(Xdr + "cNvGraphicFramePr")),
        new XElement(Xdr + "xfrm", new XElement(Ns.A + "off", new XAttribute("x", 0), new XAttribute("y", 0)), new XElement(Ns.A + "ext", new XAttribute("cx", 0), new XAttribute("cy", 0))),
        new XElement(Ns.A + "graphic", new XElement(Ns.A + "graphicData", new XAttribute("uri", Dgm.NamespaceName), names)));

    /// <summary>The attribute by which a diagram's data names its shapes.</summary>
    public static XAttribute? Naming(XElement data) => data.Element(Dgm + "extLst")?.Descendants(Dsp + "dataModelExt").Attributes("relId").FirstOrDefault();

    /// <summary>Takes the diagram back into the presentation; gives what the frame names its parts by.</summary>
    /// <param name="edit">The change under way.</param>
    /// <param name="slide">The slide's part.</param>
    /// <param name="said">What the frame named them by; null for a new diagram.</param>
    public XElement Store(PresentationDocument.Edit edit, string slide, XElement? said)
    {
        var part = drawing.Sheet.DrawingPart!;
        var there = Book.Parts.Find(part)?.Root?.Descendants(Dgm + "relIds").FirstOrDefault() ?? throw new InvalidOperationException("The diagram was deleted: a diagram leaves a slide by SlideShape.Delete.");
        var package = Book.Package;
        var given = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var names = said != null ? new XElement(said) : new XElement(Dgm + "relIds", new XAttribute(XNamespace.Xmlns + "dgm", Dgm.NamespaceName), new XAttribute(XNamespace.Xmlns + "r", Ns.R.NamespaceName));
        foreach (var (attribute, type) in kinds)
        {
            if (package.Relationship(part, (string?)there.Attribute(Ns.R + attribute) ?? "") is not { } link || type == "diagramData")
                continue;
            var theirs = Take(edit, link.Target, package.ReadBytes(link.Target));
            if (Known(link.Target) == null)
                names.SetAttributeValue(Ns.R + attribute, edit.Relate(slide, link.Type, theirs));
        }
        var data = package.Relationship(part, (string)there.Attribute(Ns.R + "dm")!)!;
        var root = package.ReadXml(data.Target);
        if (Naming(root.Root!) is { } naming && package.Relationship(part, naming.Value) is { } shown)
        {
            var theirs = Take(edit, shown.Target, package.ReadBytes(shown.Target));
            var changed = !Same(data.Target);
            naming.Value = shapes ??= edit.Relate(slide, DrawingRelationship, theirs);
            if (changed)
            {
                theirs = Take(edit, data.Target, PackageParts.Bytes(root));
                if (Known(data.Target) == null)
                    names.SetAttributeValue(Ns.R + "dm", edit.Relate(slide, data.Type, theirs));
            }
            Relate(edit, given[shown.Target], Links(shown.Target), given);
        }
        if (Known(data.Target) is { } kept)
            given[data.Target] = kept;
        Relate(edit, given[data.Target], Links(data.Target), given);
        return names;

        bool Same(string mine) => had.TryGetValue(mine, out var bytes) && bytes.AsSpan().SequenceEqual(package.ReadBytes(mine));

        string Take(PresentationDocument.Edit edit, string mine, byte[] bytes)
        {
            if (Known(mine) is { } known)
            {
                if (!Same(mine))
                    edit.Replace(known, bytes);
                return given[mine] = known;
            }
            var file = Path.GetFileNameWithoutExtension(mine).TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9');
            return given[mine] = edit.Add($"/ppt/diagrams/{file}1.xml", package.ContentType(mine), bytes);
        }
    }
}
