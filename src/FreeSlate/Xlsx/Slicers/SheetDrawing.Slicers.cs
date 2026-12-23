using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Slicers;

namespace FreeSlate.Xlsx;

public sealed partial class SheetDrawing
{
    /// <summary>The name of what a frame stands for, by the kind of its data; null for other objects.</summary>
    string? Framed(string uri, string element) =>
        Shape.Name.LocalName == "graphicFrame" && Data() is { } data && (string?)data.Attribute("uri") == uri && data.Child(element) is { } named ? SlicerMarkup.Text(named, "name") : null;

    internal string? SlicerName => Framed(SlicerMarkup.SlicerFrame, "slicer");

    internal string? TimelineName => Framed(SlicerMarkup.TimelineFrame, "timeslicer");

    /// <summary>The slicer of an object that is one; null for others.</summary>
    public Slicer? Slicer => SlicerName is { } name ? Sheet.Slicer(name) : null;

    /// <summary>The timeline of an object that is one; null for others.</summary>
    public Timeline? Timeline => TimelineName is { } name ? Sheet.Timeline(name) : null;

    /// <summary>Has the object of a slicer or a timeline name it by another name, which is the object's own.</summary>
    internal void Rename(string name) => Write(() =>
    {
        Named.SetAttributeValue("name", name);
        if (Data()?.Elements().FirstOrDefault() is { } framed)
            framed.SetAttributeValue("name", Pivot.PivotMarkup.Encode(name));
    });

    /// <summary>Gives the object a number of its own among those of all drawings, as a copy gets one.</summary>
    internal void Renumber() => Write(() =>
    {
        if (Named.Descendants().FirstOrDefault(e => e.Name.LocalName == "creationId") is { } creation)
            creation.SetAttributeValue("id", SlicerParts.NewUid());
    });

    /// <summary>Marks the object of a slicer as one the mouse can neither move nor change in its size.</summary>
    internal void Fix(bool value) => Write(() =>
    {
        if (Shape.Descendants(Xdr + "cNvGraphicFramePr").FirstOrDefault() is not { } properties)
            return;
        var locks = properties.Element(A + "graphicFrameLocks");
        if (value && locks == null)
            properties.AddFirst(locks = new XElement(A + "graphicFrameLocks"));
        locks?.SetAttributeValue("noMove", value ? "1" : null);
        locks?.SetAttributeValue("noResize", value ? "1" : null);
        if (locks is { HasAttributes: false, HasElements: false })
            locks.Remove();
    });

    /// <summary>Takes the object off the sheet, whatever protects it.</summary>
    internal void Take() => Sheet.RemoveDrawing(part, Anchor);

    /// <summary>Changes the drawing without asking whether the sheet is protected.</summary>
    void Write(Action change)
    {
        change();
        Sheet.Workbook.Parts.Write(part, Sheet.Workbook.Parts.Read(part));
    }

    /// <summary>The shape older programs show in the place of a slicer stands where the slicer does.</summary>
    static void Refit(XElement anchor, (long X, long Y, long Width, long Height) box)
    {
        static string Text(long value) => value.ToString(CultureInfo.InvariantCulture);
        if (anchor.Child("AlternateContent").Child("Fallback").Child("sp").Child("spPr").Child("xfrm") is not { } place)
            return;
        place.Child("off")?.ReplaceAttributes(new XAttribute("x", Text(box.X)), new XAttribute("y", Text(box.Y)));
        place.Child("ext")?.ReplaceAttributes(new XAttribute("cx", Text(box.Width)), new XAttribute("cy", Text(box.Height)));
    }
}
