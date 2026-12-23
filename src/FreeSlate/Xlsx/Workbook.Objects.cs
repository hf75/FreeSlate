using FreeSlate.Xlsx.Objects;

namespace FreeSlate;

public sealed partial class Workbook
{
    LegacyDrawings? legacy;

    /// <summary>The VML drawings of the sheets, which hold notes, controls and embedded objects.</summary>
    internal LegacyDrawings Legacy => legacy ??= new LegacyDrawings(this);

    bool picturesHeld;

    /// <summary>
    /// Before the workbook changes for the first time: how large the pictures of cells are, whose cells may be those of any
    /// sheet (see ObjectPlaces).
    /// </summary>
    internal void HoldPictures()
    {
        if (picturesHeld)
            return;
        picturesHeld = true;
        foreach (var sheet in sheets.ToList())
        {
            if (sheet.DrawingPart is { } drawing && Package.ReadBytes(drawing, keep: true).AsSpan().IndexOf("cameraTool"u8) >= 0)
            {
                sheet.Load();
                sheet.Hold();
            }
        }
    }

    /// <summary>Before the columns and rows of all sheets change at once, with the default font (see ObjectPlaces).</summary>
    internal void Hold()
    {
        foreach (var sheet in sheets.Where(s => s.HasCells))
        {
            sheet.Load();
            sheet.Hold();
        }
    }

    /// <summary>Brings the objects of all sheets in step with their cells, before the workbook's parts are kept or saved.</summary>
    internal void Settle()
    {
        foreach (var sheet in sheets)
            sheet.Settle();
    }

    /// <summary>Whether the workbook holds macros, whose names the objects that call them are then given in Excel's way.</summary>
    internal bool HasProject => Package.FirstRelationship(part, "vbaProject") is { External: false };
}
