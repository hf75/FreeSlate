using FreeSlate.Opc;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Sharing;

/// <summary>
/// A change of a shared workbook that its cells alone do not tell, kept in its order until the workbook is saved: the history names
/// cells by where they were when it was made.
/// </summary>
/// <param name="before">The changes before it; null for the first since the workbook was opened.</param>
abstract class SharedEdit(SharedEdit? before)
{
    readonly SharedEdit? before = before;

    /// <summary>The changes up to this one that came after another one, the oldest first; null where they do not follow that one, which was undone then.</summary>
    /// <param name="last">The last change; null for none.</param>
    /// <param name="after">The change they come after; null for all of them.</param>
    public static List<SharedEdit>? Since(SharedEdit? last, SharedEdit? after)
    {
        var list = new List<SharedEdit>();
        for (var edit = last; !ReferenceEquals(edit, after); edit = edit.before)
        {
            if (edit == null)
                return null;
            list.Add(edit);
        }
        list.Reverse();
        return list;
    }
}

/// <summary>Rows or columns were put in or taken out, or cells moved.</summary>
sealed class CellsEdited(SharedEdit? before, CellEdit edit, IReadOnlyList<LoggedCell> gone) : SharedEdit(before)
{
    public readonly CellEdit Edit = edit;

    /// <summary>What the cells held that went with it: those of the lines that were taken out, or those that others were moved onto.</summary>
    public readonly IReadOnlyList<LoggedCell> Gone = gone;
}

/// <summary>A sheet was added.</summary>
sealed class SheetMade(SharedEdit? before, Worksheet sheet, int position) : SharedEdit(before)
{
    public readonly Worksheet Sheet = sheet;
    public readonly string Name = sheet.Name;
    public readonly int Position = position;
}

/// <summary>A sheet was renamed.</summary>
sealed class SheetNamed(SharedEdit? before, Worksheet sheet, string name) : SharedEdit(before)
{
    public readonly Worksheet Sheet = sheet;
    public readonly string Old = sheet.Name, New = name;
}

/// <summary>
/// What tells the changes of a shared workbook that are in no history yet: what it was when its history was written last (null for the
/// file it was opened from), and the last change since that its cells do not tell. Undoing brings it back with the cells.
/// </summary>
sealed record SharedState(OpcPackage? Base, SharedEdit? Last)
{
    public static readonly SharedState Opened = new(null, null);
}

/// <summary>What saving wrote into the history, so that the next time the workbook is saved only what came after it is new.</summary>
/// <param name="From">What the changes were told from.</param>
/// <param name="Package">The workbook as it was saved.</param>
/// <param name="Saves">The times it was saved since it was opened, with the changes of each.</param>
sealed record SharedSaves(SharedState From, OpcPackage Package, IReadOnlyList<ChangeLog.Save> Saves);
