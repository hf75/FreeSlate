namespace FreeSlate.Xlsx;

public sealed partial class Worksheet
{
    /// <summary>Objects a macro has cut; null for none. They lie on the sheet until they are put in elsewhere, something else is copied or the macro ends.</summary>
    internal IReadOnlyList<SheetDrawing>? CutDrawings { get; set; }

    /// <summary>The objects as macros find them: what was cut is gone from the sheet at once (measured).</summary>
    internal IReadOnlyList<SheetDrawing> DrawingsLeft => CutDrawings == null ? Drawings : [.. Drawings.Where(d => !IsCut(d))];

    /// <summary>Whether an object was cut, by itself or with its group.</summary>
    internal bool IsCut(SheetDrawing drawing) => CutDrawings is { } cut && cut.Any(c => c.IsSame(drawing) || c.Kind == DrawingKind.Group && c.AllMembers.Any(m => m.IsSame(drawing)));
}
