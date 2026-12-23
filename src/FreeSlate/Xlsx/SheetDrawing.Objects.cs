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
        Sheet = sheet;
        part = "";
        id = "";
        stands = kept.Id;
        anchor = kept.Anchor;
    }

    /// <summary>The object with its copies in the sheet's parts; null for one of the drawing alone.</summary>
    internal KeptObject? Kept => stands == 0 ? null : Sheet.Objects.Find(stands) ?? throw new InvalidOperationException("The object was deleted.");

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
        get => MacroNames.Read(Kept is { } kept ? kept.Macro : (string?)Calling(Shape).Attribute("macro"), Sheet.Workbook);
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            Change(() =>
            {
                if (Kept is { } kept)
                {
                    var macro = MacroNames.Write(value, kept.Macro, Sheet.Workbook);
                    kept.Set("macro", macro.Length > 0 ? macro : null, "FmlaMacro", macro.Length > 0 ? macro : null);
                    return;
                }
                foreach (var shape in Shape.Name.LocalName == "grpSp" ? Shape.Descendants().Where(e => e.Name.LocalName is "sp" or "pic" or "cxnSp" or "graphicFrame" or "contentPart").Select(Calling).ToList() : [Calling(Shape)])
                    shape.SetAttributeValue("macro", MacroNames.Write(value, (string?)shape.Attribute("macro"), Sheet.Workbook));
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
        get => Kept is { Kind: KeptKind.Control } ? null : ObjectLinks.Read(Sheet.Workbook.Package, part, Named);
        set
        {
            if (Kept != null)
                throw new InvalidOperationException("A form control or an embedded object has no hyperlink.");
            Change(() =>
            {
                ObjectLinks.Write(Sheet.Workbook.Package, part, Named, value);
                ObjectLinks.Settle(Sheet.Workbook.Package, part, Anchor.AncestorsAndSelf().Last());
            });
        }
    }

    /// <summary>The form control an object is; null for others.</summary>
    public SheetControl? Control => Kept is { Kind: KeptKind.Control, ControlKind: not null } ? new SheetControl(Sheet, stands) : null;
}
