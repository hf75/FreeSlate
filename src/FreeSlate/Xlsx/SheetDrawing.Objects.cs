using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx;

// What stands on a sheet in several of its parts at once: form controls, ActiveX controls, embedded objects.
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

    /// <summary>The form control an object is; null for others.</summary>
    public SheetControl? Control => Kept is { Kind: KeptKind.Control, ControlKind: not null } ? new SheetControl(Sheet, stands) : null;
}
