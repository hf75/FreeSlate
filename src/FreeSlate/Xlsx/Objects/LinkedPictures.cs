using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// What files say of pictures of cells, written as Excel 16 does (measured): the picture names its cells in an extension
/// (a14:cameraTool, [MS-ODRAWXML] 2.3.1.1), stands in an alternative that has nothing for versions before 2010, and holds
/// the picture that was painted last, a metafile. Those versions read a copy in the VML drawing, which Excel no longer
/// does: a file whose copies name different cells shows those of the drawing, and one without the VML opens alike. So
/// none is made here, and one a file has goes when the picture is given other cells.
/// </summary>
static class LinkedPictures
{
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main", Xdr = DrawingMarkup.DrawingNamespace;
    static readonly XName Embed = XName.Get("embed", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
    const string Extension = "{84589F7E-364E-4C9E-8A38-B11213B215E9}";

    static XElement? Blip(XElement picture) => picture.Element(Xdr + "blipFill")?.Element(A + "blip");

    /// <summary>Has a picture name the cells it shows, or none any more.</summary>
    public static void Mark(XElement picture, string? reference)
    {
        var kind = picture.Element(Xdr + "nvPicPr")!.Element(Xdr + "cNvPicPr")!;
        var list = kind.Element(A + "extLst");
        list?.Elements(A + "ext").Where(e => e.Element(LivePictures.A14 + "cameraTool") != null).Remove();
        if (reference != null)
        {
            if (list == null)
                kind.Add(list = new XElement(A + "extLst"));
            list.Add(new XElement(A + "ext", new XAttribute("uri", Extension), new XElement(LivePictures.A14 + "cameraTool", new XAttribute(XNamespace.Xmlns + "a14", LivePictures.A14.NamespaceName), new XAttribute("cellRange", reference))));
        }
        else if (list is { HasElements: false })
            list.Remove();
    }

    /// <summary>Gives a picture another image, without what was done to the one it had: cut off, recolored, made transparent.</summary>
    static void Show(Worksheet sheet, string part, XElement picture, byte[] image)
    {
        var package = sheet.Workbook.Package;
        var fill = picture.Element(Xdr + "blipFill")!;
        var old = (string?)Blip(picture)?.Attribute(Embed);
        fill.ReplaceNodes(new XElement(A + "blip", new XAttribute(Embed, DrawingMarkup.AddPicture(package, part, image, own: true))), new XElement(A + "stretch", new XElement(A + "fillRect")));
        if (old != null && !picture.AncestorsAndSelf().Last().Descendants().Attributes(Embed).Any(a => a.Value == old) && package.Relationship(part, old) is { External: false } link)
            SheetParts.Remove(package, part, link);
    }

    /// <summary>
    /// Makes a picture one of cells: what filled it, its line and its effects go (measured), as does what was cut off the
    /// image it had. The place it has in its drawing is the caller's to change.
    /// </summary>
    public static void Link(Worksheet sheet, string part, XElement picture, string reference)
    {
        RemoveCopies(sheet, [picture]);
        if (LivePictures.Reference(picture) == null)
            picture.Element(Xdr + "spPr")?.Elements().Where(e => e.Name.LocalName is not ("xfrm" or "prstGeom" or "custGeom")).ToList().ForEach(e => e.Remove());
        Mark(picture, reference);
        if (LivePictures.Image(sheet, reference) is { } image)
            Show(sheet, part, picture, image);
    }

    /// <summary>Makes a picture of cells an ordinary one, which goes on showing what it does now (measured).</summary>
    public static void Unlink(Worksheet sheet, string part, XElement picture)
    {
        RemoveCopies(sheet, [picture]);
        if (LivePictures.Reference(picture) is { } reference && LivePictures.Image(sheet, reference) is { } image)
        {
            var cut = picture.Element(Xdr + "blipFill")?.Element(A + "srcRect");
            Show(sheet, part, picture, image);
            Blip(picture)!.AddAfterSelf(cut);
        }
        Mark(picture, null);
    }

    /// <summary>
    /// Takes the copies of pictures of cells out of the VML drawing: left behind, each would be a picture of its own there.
    /// </summary>
    public static void RemoveCopies(Worksheet sheet, IEnumerable<XElement> within)
    {
        foreach (var camera in within.SelectMany(e => e.DescendantsAndSelf(LivePictures.A14 + "cameraTool")).ToList())
        {
            if (SheetObjects.Number((string?)camera.Attribute("spid")) is > 0 and var id && LegacyDrawing.Of(sheet)?.Shapes.FirstOrDefault(s => s.Id == id && s.Type == "Pict") is { } shape)
                sheet.RemoveShape(shape);
            camera.Attribute("spid")?.Remove();
        }
    }

    /// <summary>Whether a drawing has a picture of cells, looked for without reading it as XML.</summary>
    static bool Holds(OpcPackage package, string part) => package.ReadBytes(part, keep: true).AsSpan().IndexOf("cameraTool"u8) >= 0;

    /// <summary>Gives the pictures of cells on a copied sheet images of their own.</summary>
    public static void Separate(Worksheet copy)
    {
        var parts = copy.Workbook.Parts;
        if (copy.DrawingPart is { } part && Holds(copy.Workbook.Package, part) && Separate(copy.Workbook.Package, part, parts.Read(part).Root!))
            parts.Write(part, parts.Read(part));
    }

    /// <summary>Gives the pictures of cells in a copy images of their own: the cells of the copy may come to look otherwise.</summary>
    public static bool Separate(OpcPackage package, string part, XElement copy)
    {
        var made = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var camera in copy.DescendantsAndSelf(LivePictures.A14 + "cameraTool").ToList())
        {
            if (camera.Ancestors(Xdr + "pic").FirstOrDefault() is not { } picture || Blip(picture)?.Attribute(Embed) is not { } embed || package.Relationship(part, embed.Value) is not { External: false } link || !package.Exists(link.Target))
                continue;
            if (!made.TryGetValue(embed.Value, out var id))
                made[embed.Value] = id = SheetParts.Copy(package, part, link);
            embed.Value = id;
        }
        return made.Count > 0;
    }

    /// <summary>
    /// The pictures of cells a file is to hold that are not those it has, for a workbook that is saved: of sheets whose
    /// cells or objects were changed. Excel paints them anew too, where a cell changes. A picture that another object shows
    /// as well stays, as does one in another format.
    /// </summary>
    public static IEnumerable<(string Part, byte[] Image)> Stale(Workbook book)
    {
        var package = book.Package;
        Dictionary<string, int>? used = null;
        var seen = new Dictionary<string, (byte[] Image, int Times)>(StringComparer.OrdinalIgnoreCase);
        foreach (var sheet in book.Sheets)
        {
            if (sheet.DrawingPart is not { } part || !Holds(package, part) || book.Parts.Read(part).Root is not { } root)
                continue;
            foreach (var picture in root.Descendants(Xdr + "pic"))
            {
                if (LivePictures.Reference(picture) is not { } reference || ControlCells.Find(sheet, reference) is not var (of, _) || !of.Changed && !(of.DrawingPart is { } drawn && package.Changes.Replaced.ContainsKey(drawn))
                    || package.Relationship(part, (string?)Blip(picture)?.Attribute(Embed) ?? "") is not { External: false } link || !link.Target.EndsWith(".emf", StringComparison.OrdinalIgnoreCase) || !package.Exists(link.Target))
                    continue;
                if (LivePictures.Image(sheet, reference) is not { } image)
                    continue;
                if (!seen.TryGetValue(link.Target, out var known))
                    known = (image, 0);
                else if (!known.Image.AsSpan().SequenceEqual(image))
                    known = (known.Image, int.MinValue);
                seen[link.Target] = (known.Image, known.Times + 1);
            }
        }
        foreach (var (name, (image, times)) in seen)
        {
            if (times > 0 && times == (used ??= Used(book)).GetValueOrDefault(name) && !image.AsSpan().SequenceEqual(package.ReadBytes(name)))
                yield return (name, image);
        }
    }

    /// <summary>How many elements of all drawings show each picture; one that a part names otherwise counts for many.</summary>
    static Dictionary<string, int> Used(Workbook book)
    {
        var package = book.Package;
        var used = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (var source in package.PartNames.Where(n => n.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)).Select(OpcPackage.SourcePart).ToList())
        {
            foreach (var link in package.Relationships(source).Where(r => !r.External && r.Is("image")))
            {
                var times = source.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) && source.StartsWith("/xl/drawings/", StringComparison.OrdinalIgnoreCase) && package.Exists(source)
                    ? book.Parts.Read(source).Root!.Descendants().Attributes(Embed).Count(a => a.Value == link.Id) : 1 << 20;
                used[link.Target] = used.GetValueOrDefault(link.Target) + times;
            }
        }
        return used;
    }
}
