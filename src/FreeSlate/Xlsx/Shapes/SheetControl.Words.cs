using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx;

public sealed partial class SheetControl
{
    /// <summary>Whether the drawing has the control's caption, whose letters can be changed there one by one.</summary>
    internal bool HasWords => ObjectNames.HasText(Kind) && Kept.Stand != null;

    /// <summary>Gives the caption, after it was changed in the drawing, to the other places a file has it at: what older versions read, and the same shape for other programs.</summary>
    internal void RepeatWords()
    {
        if (Kept is not { Stand: { } drawn } kept)
            return;
        var runs = TextRuns;
        foreach (var other in DrawingAnchors.Others(drawn))
            ControlText.Write(other, runs, Sheet.Workbook, Kind);
        kept.Changed("drawing");
        if (kept.Shape is { } shape)
        {
            ControlText.Write(shape, runs, TextAlignment, Kind == ControlKind.Button && Sheet.Kind != SheetKind.Dialog);
            kept.Changed("legacy");
        }
        kept.Write();
    }
}
