using System.Runtime.CompilerServices;
using System.Xml.Linq;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx;

/// <summary>
/// A file of another program in a sheet, or a link to one (an OLEObject of Excel's interface). What the sheet shows is a
/// picture that program made when the object was last open, or an icon. Nothing here runs a program: a window hands the
/// file to the one it belongs to, and gives back what became of it (<see cref="Update"/>).
/// </summary>
public sealed class EmbeddedObject
{
    static readonly ConditionalWeakTable<byte[], OleContent> Known = [];

    internal EmbeddedObject(SheetDrawing drawing) => Drawing = drawing;

    /// <summary>The object on its sheet: its name, its place, whether it prints, the macro a click calls.</summary>
    public SheetDrawing Drawing { get; }

    KeptObject Kept => Drawing.Kept!;

    XElement Entry => Kept.Entry!;

    /// <summary>Whether an icon stands for the file, rather than a picture of what is in it.</summary>
    public bool IsIcon => (string?)Entry.Attribute("dvAspect") == "DVASPECT_ICON";

    /// <summary>Whether the file lies elsewhere and the sheet has only a picture of it.</summary>
    public bool IsLinked => Entry.Attribute("link") != null;

    /// <summary>Where the file of a linked object lies, as the workbook has it: an address or a path; null for an embedded one.</summary>
    public string? LinkPath => Linked?.Address;

    (string Address, string Program)? Linked =>
        (string?)Entry.Attribute("link") is { } link && link.IndexOf('[') is >= 0 and var from && link.IndexOf(']', from) is >= 0 and var to ? Drawing.Sheet.Workbook.Links.Object(link[(from + 1)..to]) : null;

    string Said => (string?)Entry.Attribute("progId") ?? "";

    /// <summary>
    /// The program the file belongs to, by the id Windows knows it by: Excel.Sheet.12, Word.Document.12, AcroExch.Document;
    /// Package for a file of any kind, which opens with the program its name says.
    /// </summary>
    public string ProgramId => IsLinked ? Linked is { Program.Length: > 0 } linked ? linked.Program : Said : Held?.ProgramId ?? Said;

    /// <summary>The name of the file, without a path. A file of Office may have none of its own; then it is that of its part.</summary>
    public string FileName => LinkPath is { } path ? path[(path.LastIndexOfAny(['/', '\\']) + 1)..] : Held?.FileName ?? "";

    /// <summary>The bytes of the embedded file, as the program it belongs to would have saved them; null for a linked one.</summary>
    public byte[]? Content => Held?.Data;

    OleContent? Held
    {
        get
        {
            var package = Drawing.Sheet.Workbook.Package;
            if (IsLinked || Kept.Link is not { External: false } link || !package.Exists(link.Target))
                return null;
            return Known.GetValue(package.ReadBytes(link.Target, keep: true), bytes => OleContent.Read(bytes, link.Target, package.ContentType(link.Target), Said));
        }
    }

    /// <summary>
    /// Gives the object another file of its kind in the place of the one it has, and another picture to show, when the
    /// program it belongs to has changed it. Without a picture it goes on showing the one it has.
    /// </summary>
    /// <exception cref="InvalidOperationException">A linked object, or a protected sheet.</exception>
    public void Update(byte[] file, byte[]? picture = null)
    {
        ArgumentNullException.ThrowIfNull(file);
        if (picture != null)
            Worksheet.PictureSize(picture);
        var (sheet, kept) = (Drawing.Sheet, Kept);
        if (Held is not { } held)
            throw new InvalidOperationException("The file of a linked object is not in the workbook.");
        sheet.Drawable();
        var package = sheet.Workbook.Package;
        var part = kept.Link!.Target;
        var changed = held.With(package.ReadBytes(part), file);
        // The object of a copied sheet has its file in common with the one it is a copy of.
        if (package.PartNames.Where(n => n.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)).Select(Opc.OpcPackage.SourcePart).Sum(s => package.Relationships(s).Count(r => !r.External && string.Equals(r.Target, part, StringComparison.OrdinalIgnoreCase))) > 1)
        {
            var id = SheetParts.Copy(package, sheet.Part!, kept.Link);
            RangeEditor.Unrelate(package, sheet.Part!, kept.Link.Id);
            part = package.Relationship(sheet.Part!, id)!.Target;
            EmbeddedMarkup.Name(Entry, id);
            kept.Changed("entry");
        }
        package.Replace(part, changed);
        if (picture != null)
            EmbeddedMarkup.Show(kept, picture);
        kept.Write();
        sheet.Workbook.Parts.Renewed();
        sheet.Touch();
    }
}

public sealed partial class SheetDrawing
{
    /// <summary>The file of another program an object is; null for others.</summary>
    public EmbeddedObject? Embedded => Kept is { Kind: KeptKind.Embedded } ? new EmbeddedObject(this) : null;
}

public sealed partial class Worksheet
{
    /// <summary>
    /// Embeds a file of any kind in the sheet (OLEObjects.Add with Filename and DisplayAsIcon) over all other objects, at a
    /// place in points. It shows as an icon with the file's name below, or as a picture of what is in it, which only a
    /// program that knows the file can make. The object is named by its number (Object 1), and moves with its cells.
    /// </summary>
    /// <param name="fileName">The file's name with its extension, by which the program it belongs to is found; a path before it is left out.</param>
    /// <param name="picture">The bytes of a PNG, JPEG, EMF or another picture to show in the place of an icon.</param>
    /// <exception cref="InvalidOperationException">A protected sheet.</exception>
    public SheetDrawing AddEmbedded(byte[] file, string fileName, double left, double top, byte[]? picture = null)
    {
        ArgumentNullException.ThrowIfNull(file);
        ArgumentNullException.ThrowIfNull(fileName);
        var name = OleContent.Leaf(fileName) ?? throw new ArgumentException("The file has no name.", nameof(fileName));
        var (image, width, height) = picture != null ? (picture, PictureSize(picture).Width, PictureSize(picture).Height) : Painting.EmbeddedIcon.Draw(name, Workbook);
        // Its edges lie on whole pixels, as those of controls do (measured: 20 points from the edge is 19.5).
        var box = Points(left, top, width, height);
        Drawable();
        return EmbeddedMarkup.Add(this, file, name, image, picture == null, (box.Item1 / 9525 * 9525, box.Item2 / 9525 * 9525, (long)Math.Round(box.Item3 / 9525.0) * 9525, (long)Math.Round(box.Item4 / 9525.0) * 9525));
    }
}
