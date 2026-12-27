using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// What the application has of drawings: which of them are selected, and the look that was picked up from one.
public sealed partial class ExcelApplication
{
    /// <summary>The look Shape.PickUp took, for Shape.Apply.</summary>
    internal ShapeModel? PickedUp { get; set; }

    /// <summary>
    /// The 3D models macros put on sheets since the user last saw them: Excel has not drawn them yet, and turns them for the
    /// first time within the frame they have (measured: vbaexcel3/39-models); after that their frames follow them.
    /// </summary>
    internal HashSet<(Worksheet Sheet, int Number)> UnseenModels { get; } = [];

    /// <summary>Selects objects on the sheet in front: Selection is one of the old drawing objects then, or all of them together.</summary>
    /// <param name="sheet">The sheet, or what the shapes in a chart stand on.</param>
    /// <param name="drawings">The objects.</param>
    /// <param name="replace">Whether they take the place of what was selected, or come to it.</param>
    /// <param name="isFrame">Whether it is by their frames that charts are selected (<see cref="SelectPieceAsync"/>).</param>
    internal async ValueTask SelectDrawingsAsync(Worksheet sheet, IReadOnlyList<SheetDrawing> drawings, bool replace, bool? isFrame = null)
    {
        if (sheet.Ground != ActiveSheet)
            throw ExcelErrors.Failed("Select method of Shape class failed");
        if (drawings.Count == 0)
            return;
        // What is hidden cannot be selected (measured).
        if (drawings.Any(d => d.Hidden))
            throw DrawingErrors.Denied();
        var all = new List<SheetDrawing>();
        if (!replace && SelectedObject is IDrawn { Drawings: var before })
            all.AddRange(before);
        foreach (var drawing in drawings)
        {
            if (!all.Exists(d => d.Number == drawing.Number && d.Home == drawing.Home))
                all.Add(drawing);
        }
        // A chart becomes the active one, the first of several for the moment until the next comes to it (measured).
        if (all[0].Kind == DrawingKind.Chart && sheet.Canvas == null && (replace || all.Count == 1))
            await SelectPieceAsync(new ChartAreaObject(ChartObject.Of(all[0])), isFrame);
        else if (all.Count == 1)
            await LeaveObjectAsync();
        if (all.Count > 1)
        {
            await LeaveObjectAsync();
            SelectedObject = new OldObjects(sheet, all);
        }
        else if (all[0].Kind != DrawingKind.Chart || sheet.Canvas != null)
            SelectedObject = OldObject.Selected(all[0]);
    }

    /// <summary>Objects of a sheet went: what was selected of them is so no longer, and the cells are again.</summary>
    internal void Forget(Worksheet sheet)
    {
        if (!selected.TryGetValue(sheet, out var one))
            return;
        if (one is NoteTextBoxObject { IsAlive: false })
            selected.Remove(sheet);
        if (one is not IDrawn drawn)
            return;
        try
        {
            foreach (var drawing in drawn.Drawings)
                _ = drawing.Index;
        }
        catch (Exception e) when (e is InvalidOperationException or FreeSlate.Vba.VbaException)
        {
            selected.Remove(sheet);
        }
    }

    /// <summary>The bytes of one of the host's files.</summary>
    internal byte[] ReadFile(string path) => BytesOf(FilesNeeded(), path);
}

/// <summary>An object that stands for some drawings, which Selection can be.</summary>
interface IDrawn
{
    IReadOnlyList<SheetDrawing> Drawings { get; }
}
