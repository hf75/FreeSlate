using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Editing
{
    /// <summary>
    /// The edits that moved cells of a workbook, in the order they were made: whoever has to know where some cells are later (a range a macro holds) keeps
    /// the last one of the time it looked, and finds those that came after it from there. Nobody else keeps them, so that those before the oldest place
    /// somebody looks from are gone.
    /// </summary>
    sealed class EditTrail
    {
        /// <summary>The edit; null at the beginning, before the first.</summary>
        public CellEdit? Edit { get; private init; }

        /// <summary>The one after it; null for the last.</summary>
        public EditTrail? Next { get; private set; }

        public EditTrail Add(CellEdit edit) => Next = new EditTrail { Edit = edit };
    }
}

namespace FreeSlate
{
    public sealed partial class Workbook
    {
        /// <summary>The last of the edits that moved cells.</summary>
        internal EditTrail Trail { get; private set; } = new();

        /// <summary>Cells were moved: whoever holds some finds where they went.</summary>
        internal void Moved(CellEdit edit) => Trail = Trail.Add(edit);
    }
}
