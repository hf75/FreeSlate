using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx;

/// <summary>Where a click on an object leads (Shape.Hyperlink).</summary>
/// <param name="Address">Where it leads outside the workbook: a page, a file, a mail address; null for a place in the workbook.</param>
/// <param name="Location">The place within: a cell ("Sheet2!A1") or a defined name of the workbook or of the file, or the part of a page behind its #.</param>
/// <param name="Tip">The text shown when the pointer rests on the object.</param>
public sealed record ObjectLink(string? Address, string? Location = null, string? Tip = null);

// What stands on a sheet in several of its parts at once: form controls, ActiveX controls, embedded objects. And what a
// click on an object does.
public sealed partial class SheetDrawing
{
    /// <summary>The number of the VML shape an object goes with that stands in several parts; 0 for one of the drawing alone.</summary>
    readonly int stands;

    /// <summary>An object the drawing does not have: older files keep controls in the VML alone.</summary>
    internal SheetDrawing(Worksheet sheet, KeptObject kept)
    {
        Home = sheet;
        part = "";
        id = "";
        stands = kept.Id;
        anchor = kept.Anchor;
    }

    /// <summary>An object other parts of the sheet have copies of: one that stands on the sheet itself, or the member of a group it is.</summary>
    internal static SheetDrawing Of(Worksheet sheet, KeptObject kept)
    {
        if (kept.Group is { } group && sheet.DrawingPart is { } part && sheet.Workbook.Parts.Read(part).Root is { } root)
        {
            var id = Id(group);
            var nth = DrawingAnchors.Of(root).TakeWhile(a => a != group).Count(a => Id(a) == id);
            if (new SheetDrawing(sheet, part, group, nth).AllMembers.FirstOrDefault(m => m.stands == kept.Id) is { } member)
                return member;
        }
        return new SheetDrawing(sheet, kept);
    }

    /// <summary>The object with its copies in the sheet's parts; null for one of the drawing alone.</summary>
    internal KeptObject? Kept => stands == 0 ? null : Home.Objects.Find(stands) ?? throw new InvalidOperationException("The object was deleted.");

    /// <summary>
    /// Puts a copy of the object on a sheet of the workbook, its own or another, over all others there, as large as the
    /// object and with its corner at a place in points (Shape.Copy and Worksheet.Paste; Shape.Duplicate). The copy goes
    /// with what the object has: its macro, its link, the cells it names, for a control its settings. It gets the next
    /// number of the sheet, and a name that is a kind with the object's number (Rectangle 1) goes on with the new one, as
    /// those of objects do that are copied with their cells.
    /// </summary>
    /// <exception cref="InvalidOperationException">
    /// A member of a group, which is copied whole; the frame of a dialog; a sheet of another workbook; a dialog sheet for
    /// an object of a sheet of cells, or the other way round; a protected sheet.
    /// </exception>
    public SheetDrawing CopyTo(Worksheet sheet, double left, double top) => CopyTo(sheet, left, top, null);

    /// <summary>Puts a copy of the object in a chart of the workbook, over all other shapes there, with its corner at a place in points from the chart's.</summary>
    /// <exception cref="InvalidOperationException">
    /// An object a chart does not take: another chart, a control, an embedded file, ink, a slicer, a picture of cells or a group with such; a chart of one of the kinds Excel 2016 brought, which take none; a
    /// member of a group; a chart of another workbook or on a protected sheet.
    /// </exception>
    public SheetDrawing CopyTo(Chart chart, double left, double top)
    {
        ArgumentNullException.ThrowIfNull(chart);
        return CopyTo(chart.Canvas, left, top, chart);
    }

    /// <summary>Whether a chart takes the object.</summary>
    internal bool FitsChart => Kind switch
    {
        DrawingKind.Shape or DrawingKind.Connector => true,
        DrawingKind.Picture => Kept == null && Painting.LivePictures.Reference(Shape) == null,
        DrawingKind.Group => AllMembers.All(m => m.FitsChart),
        _ => false,
    };

    SheetDrawing CopyTo(Worksheet sheet, double left, double top, Chart? chart)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        if (!ReferenceEquals(sheet.Workbook, Home.Workbook))
            throw new InvalidOperationException($"The {(chart == null ? "sheet " + sheet.Name : "chart " + chart.Drawing.Name)} belongs to another workbook.");
        if (parent != null)
            throw new InvalidOperationException("The object is a member of a group, which is copied whole.");
        if (Kept?.ControlKind == ControlKind.Dialog || (sheet.Kind == SheetKind.Dialog) != (Home.Kind == SheetKind.Dialog))
            throw new InvalidOperationException("The frame of a dialog stays on its sheet, and dialog sheets and sheets of cells do not take each other's objects.");
        if (chart != null)
        {
            chart.Classic("shapes");
            if (!FitsChart)
                throw new InvalidOperationException("A chart takes shapes, lines, pictures and groups of them, no other objects.");
        }
        if (Home.Canvas == null)
            Home.Reached();
        sheet.Drawable();
        ObjectCopies.Put(sheet, Home, part, Anchor, Kept, Box(new DrawingEdits.Geometry(Sheet)), Placement);
        var copy = Kept is { Drawn: null } ? sheet.Drawings[^1]
            : new SheetDrawing(sheet, sheet.DrawingPart!, DrawingAnchors.Of(sheet.Workbook.Parts.Read(sheet.DrawingPart!).Root!).Last());
        (copy.Left, copy.Top) = (left, top);
        return copy;
    }

    // ---------------------------------------------------------------- what a click does

    /// <summary>
    /// The macro a click on the object calls (Shape.OnAction): Module1.Go, 'Other book.xlsm'!Go, 'Go 1, 2' with arguments;
    /// empty for none. Nothing runs here: a window says that the object under the mouse calls one, and the program around
    /// it may. Any object can have one, a form control and a picture as well as a chart. A group has none of its own (as
    /// Excel does it, measured): given to a group it is given to each of its members, and the group goes on saying that it
    /// has none.
    /// </summary>
    /// <exception cref="InvalidOperationException">The name of no macro, or a protected sheet.</exception>
    public string Macro
    {
        get => MacroNames.Read(Kept is { } kept ? kept.Macro : (string?)Calling(Shape).Attribute("macro"), Home.Workbook);
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            Change(() =>
            {
                if (Kept is { } kept)
                {
                    var macro = MacroNames.Write(value, kept.Macro, Home.Workbook, control: true);
                    kept.Set("macro", macro.Length > 0 ? macro : null, "FmlaMacro", macro.Length > 0 ? macro : null);
                    return;
                }
                foreach (var shape in Shape.Name.LocalName == "grpSp" ? Shape.Descendants().Where(e => e.Name.LocalName is "sp" or "pic" or "cxnSp" or "graphicFrame" or "contentPart").Select(Calling).ToList() : [Calling(Shape)])
                    shape.SetAttributeValue("macro", MacroNames.Write(value, (string?)shape.Attribute("macro"), Home.Workbook, control: false));
            });
        }
    }

    /// <summary>The element that says which macro an object calls: its own, and one within that of ink.</summary>
    static XElement Calling(XElement shape) => shape.Name.LocalName == "contentPart" && shape.Element(DrawingInk.Xdr14 + "nvPr") is { } within ? within : shape;

    /// <summary>
    /// Where a click on the object leads; null for nowhere. An address may name the place behind a #. As in Excel
    /// (measured) a link given replaces the one it had, tip and all; the place does not follow when its cells move or its
    /// sheet is renamed; the object may call a macro besides; and a form control has no link.
    /// </summary>
    /// <exception cref="InvalidOperationException">A form control, or a protected sheet.</exception>
    public ObjectLink? Link
    {
        get => Kept is { Kind: KeptKind.Control } ? null : ObjectLinks.Read(Home.Workbook.Package, part, Named);
        set
        {
            if (Kept != null)
                throw new InvalidOperationException("A form control or an embedded object has no hyperlink.");
            Change(() =>
            {
                ObjectLinks.Write(Home.Workbook.Package, part, Named, value);
                ObjectLinks.Settle(Home.Workbook.Package, part, Anchor.AncestorsAndSelf().Last());
            });
        }
    }

    /// <summary>The form control an object is; null for others.</summary>
    public SheetControl? Control => Kept is { Kind: KeptKind.Control, ControlKind: not null } ? new SheetControl(Home, stands) : null;
}
