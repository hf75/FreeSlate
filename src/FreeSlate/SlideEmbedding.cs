using System.Xml.Linq;
using FreeSlate.Odf;
using FreeSlate.Opc;
using FreeSlate.Pptx;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate;

// Files of other programs on slides (catalog: shape.ole; p:oleObj, ECMA-376 Part 1, 19.3.2.4), with the code sheets have for what such a file is packed in.
public sealed partial class PresentationDocument
{
    /// <summary>
    /// Embeds a file of any kind in a slide, over all its other objects. It shows as an icon with the file's name below, or as a picture of what is in it, which only a program that knows the file can make. A double
    /// click in PowerPoint opens it with the program it belongs to.
    /// </summary>
    /// <param name="slide">The slide's id.</param>
    /// <param name="file">The bytes of the file.</param>
    /// <param name="fileName">The file's name with its extension, by which the program it belongs to is found; a path before it is left out.</param>
    /// <param name="left">Its place in points; without one it stands in the middle of the slide.</param>
    /// <param name="top">Its place from the top.</param>
    /// <param name="picture">The bytes of a PNG, JPEG, EMF or another picture to show in the place of an icon.</param>
    public SlideShape AddEmbedded(uint slide, byte[] file, string fileName, double? left = null, double? top = null, byte[]? picture = null)
    {
        ArgumentNullException.ThrowIfNull(file);
        ArgumentNullException.ThrowIfNull(fileName);
        var called = OleContent.Leaf(fileName) ?? throw new ArgumentException("The file has no name.", nameof(fileName));
        var (image, size) = (picture, picture == null ? default : SizeOf(picture));
        if (image == null)
        {
            using var book = Workbook.Create();
            var drawn = Xlsx.Painting.EmbeddedIcon.Draw(called, book);
            (image, size) = (drawn.Image, (drawn.Width, drawn.Height));
        }
        var box = Sized(size, left, top, null, null);
        return Added(slide, "Object", (edit, id, name) =>
        {
            var part = PartOf(slide);
            // A file of Office 2007 or later is a part itself, any other one stands in the packager's.
            var kind = OleContent.KindOf(file);
            var held = kind != null
                ? edit.Relate(part, "package", edit.Add("/ppt/embeddings/" + kind.Part + "1" + kind.Extension, kind.ContentType, file))
                : edit.Relate(part, "oleObject", edit.Add("/ppt/embeddings/oleObject1.bin", "application/vnd.openxmlformats-officedocument.oleObject", OleContent.Pack(called, file)));
            var program = kind?.Program ?? "Package";
            var ole = new XElement(Ns.P + "oleObj", new XAttribute("name", program.Split('.')[0] switch { "Excel" => "Worksheet", "Word" => "Document", "PowerPoint" => "Presentation", _ => "Packager Shell Object" }),
                picture == null ? new XAttribute("showAsIcon", "1") : null, new XAttribute(Ns.R + "id", held), new XAttribute("imgW", box.Width), new XAttribute("imgH", box.Height), new XAttribute("progId", program),
                new XElement(Ns.P + "embed"), Pictured(0, "", new XElement(Ns.A + "blip", new XAttribute(Ns.R + "embed", edit.Picture(part, image))), box));
            var frame = Frame(id, name, box, new XElement(Ns.P + "nvPr"), ole, "http://schemas.openxmlformats.org/presentationml/2006/ole");
            frame.Element(Ns.P + "nvGraphicFramePr")!.Element(Ns.P + "cNvGraphicFramePr")!.ReplaceNodes(new XElement(Ns.A + "graphicFrameLocks", new XAttribute("noChangeAspect", "1")));
            return frame;
        });
    }

    static (double Width, double Height) SizeOf(byte[] picture) =>
        OdfPictures.Size(picture) is { } size && !IsDrawn(picture) ? size : throw new ArgumentException("The bytes are no picture that can stand for a file: PNG, JPEG, GIF, BMP, TIFF, EMF or WMF.", nameof(picture));

    /// <summary>A part as it is now or in the change under way; null for none.</summary>
    internal (byte[] Bytes, string Type)? PartNow(string part) => !(edit?.Exists(part) ?? package.Exists(part)) ? null : edit != null ? (edit.Bytes(part), edit.ContentType(part)) : (package.ReadBytes(part), package.ContentType(part));

    /// <summary>A relationship of a part as it is now or in the change under way.</summary>
    internal Relationship? LinkNow(string part, string id) => LinksOf(part).FirstOrDefault(r => r.Id == id);

    /// <summary>Gives an embedded object other bytes of its file, and another picture.</summary>
    internal void Embed(SlideShape shape, byte[] file, byte[]? picture) => Edited(edit =>
    {
        var part = PartOf(shape.Slide);
        edit.Root(part);
        var oles = SlideEmbedding.Of(shape.Element);
        if (oles.Count == 0 || oles[0].Attribute(Ns.R + "id")?.Value is not { } id || edit.Relationship(part, id) is not { External: false } link || !edit.Exists(link.Target))
            throw new InvalidOperationException("The file of a linked object is not in the presentation.");
        var bytes = edit.Bytes(link.Target);
        var changed = OleContent.Read(bytes, link.Target, edit.ContentType(link.Target), oles[0].Str("progId") ?? "").With(bytes, file);
        // An object of a copied slide can have its file in common with the one it is a copy of.
        var shared = Slides.Select(s => s.Part).Concat(Layouts.Select(l => l.Part)).Concat(Masters.Select(m => m.Part)).Distinct(StringComparer.OrdinalIgnoreCase).Sum(p => edit.Relationships(p).Count(r => !r.External && string.Equals(r.Target, link.Target, StringComparison.OrdinalIgnoreCase)));
        if (shared > 1)
            edit.Retarget(part, id, edit.Add(link.Target, edit.ContentType(link.Target), changed));
        else
            edit.Replace(link.Target, changed);
        if (picture == null)
            return;
        // An old picture beside the slide makes room for one the object holds itself.
        foreach (var ole in oles.Where(o => o.Attribute("spid") != null))
        {
            var spid = ole.Str("spid")!;
            Renewed(edit, this, part, part, ole);
            foreach (var drawing in edit.Relationships(part).Where(r => r.Is("vmlDrawing") && !r.External && edit.Exists(r.Target)).ToList())
                Forget(edit, part, drawing, spid);
        }
        var shown = edit.Picture(part, picture);
        foreach (var blip in oles.Elements(Ns.P + "pic").Elements(Ns.P + "blipFill").Elements(Ns.A + "blip"))
            blip.SetAttributeValue(Ns.R + "embed", shown);
    });
}

/// <summary>
/// A file of another program on a slide, or a link to one (an OLEFormat of PowerPoint's interface). What the slide shows is a picture that program made when the object was last open, or an icon. Nothing here runs a
/// program: a window hands the file to the one it belongs to, and gives back what became of it (<see cref="Update"/>).
/// </summary>
public sealed class SlideEmbedding
{
    internal SlideEmbedding(SlideShape shape) => Shape = shape;

    /// <summary>The object on its slide: its name, its place.</summary>
    public SlideShape Shape { get; }

    /// <summary>What says which file an object holds, in each of the alternatives of a file for several versions.</summary>
    internal static List<XElement> Of(XElement element) => [.. element.Elements(Ns.A + "graphic").Elements(Ns.A + "graphicData").DescendantsAndSelf(Ns.P + "oleObj")];

    XElement Entry => Of(Shape.Element).FirstOrDefault() ?? throw new InvalidOperationException("The object holds no file.");

    PresentationDocument Deck => Shape.Document;

    string Part => Deck.PartOf(Shape.Slide);

    Relationship? Link => Entry.Attribute(Ns.R + "id")?.Value is { } id ? Deck.LinkNow(Part, id) : null;

    /// <summary>Whether an icon stands for the file, rather than a picture of what is in it.</summary>
    public bool IsIcon => Entry.Bool("showAsIcon") == true;

    /// <summary>Whether the file lies elsewhere and the slide has only a picture of it.</summary>
    public bool IsLinked => Entry.Element(Ns.P + "link") != null || Link is { External: true };

    /// <summary>Where the file of a linked object lies: an address or a path; null for an embedded one.</summary>
    public string? LinkPath => IsLinked ? Link?.Target : null;

    /// <summary>
    /// The program the file belongs to, by the id Windows knows it by: Excel.Sheet.12, Word.Document.12, AcroExch.Document; Package for a file of any kind, which opens with the program its name says.
    /// </summary>
    public string ProgramId => Held?.ProgramId is { Length: > 0 } held ? held : Entry.Str("progId") ?? "";

    /// <summary>The name of the file, without a path. A file of Office may have none of its own; then it is that of its part.</summary>
    public string FileName => LinkPath is { } path ? path[(path.LastIndexOfAny(['/', '\\']) + 1)..] : Held?.FileName ?? "";

    /// <summary>The bytes of the embedded file, as the program it belongs to would have saved them; null for a linked one.</summary>
    public byte[]? Content => Held?.Data;

    OleContent? Held => IsLinked || Link is not { External: false } link || Deck.PartNow(link.Target) is not var (bytes, type) ? null : OleContent.Read(bytes, link.Target, type, Entry.Str("progId") ?? "");

    /// <summary>
    /// Gives the object another file of its kind in the place of the one it has, and another picture to show, when the program it belongs to has changed it. Without a picture it goes on showing the one it has.
    /// </summary>
    /// <exception cref="InvalidOperationException">A linked object.</exception>
    public void Update(byte[] file, byte[]? picture = null)
    {
        ArgumentNullException.ThrowIfNull(file);
        Deck.Embed(Shape, file, picture);
    }
}

public sealed partial class SlideShape
{
    /// <summary>The file of another program an object is; null for others.</summary>
    public SlideEmbedding? Embedded => Kind == SlideShapeKind.Embedded && SlideEmbedding.Of(Element).Count > 0 ? new SlideEmbedding(this) : null;
}
