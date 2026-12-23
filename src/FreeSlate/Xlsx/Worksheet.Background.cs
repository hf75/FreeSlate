using System.Xml.Linq;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

/// <summary>The picture behind a sheet's cells (Page Layout, Background).</summary>
public sealed partial class Worksheet
{
    /// <summary>
    /// The picture behind the sheet's cells, the bytes of its file; null for none. A window shows it in tiles from the
    /// sheet's corner on, a pixel of the picture for one of the screen at every zoom, under the fills of cells and the lines
    /// between them. It is never printed.
    /// </summary>
    public byte[]? BackgroundPicture => Workbook.Package is { } package && BackgroundPart is { } part && package.Exists(part) ? package.ReadBytes(part) : null;

    /// <summary>The part of the picture behind the cells; null for none.</summary>
    internal string? BackgroundPart =>
        Part != null && SheetSections.Find(this, "picture") is { } picture && (string?)picture.Attribute(XName.Get("id", OfficeRelationships)) is { } id
        && Workbook.Package.Relationship(Part, id) is { External: false } relationship ? relationship.Target : null;

    /// <summary>Puts a picture behind the sheet's cells: the bytes of a PNG, JPEG, GIF, BMP, TIFF, EMF or WMF file; null takes away the one there is.</summary>
    public void SetBackgroundPicture(byte[]? picture)
    {
        if (picture != null)
            PictureSize(picture);
        RangeEditor.Ready(this);
        if (Part == null)
            throw new InvalidOperationException($"{Name} has no place in a file yet.");
        var package = Workbook.Package;
        var had = SheetSections.Find(this, "picture") is { } old && (string?)old.Attribute(XName.Get("id", OfficeRelationships)) is { } id ? package.Relationship(Part, id) : null;
        var added = picture != null ? DrawingMarkup.AddPicture(package, Part, picture) : null;
        if (picture == null && had == null && !Sections.Exists(s => s.Name == "picture"))
            return;
        SheetSections.Change(this, "picture", element => element.SetAttributeValue(XName.Get("id", OfficeRelationships), added));
        if (had != null && had.Id != added)
            SheetParts.Remove(package, Part, had);
    }
}
