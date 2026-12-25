using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// What the application has of drawings: which of them are selected, and the look that was picked up from one.
public sealed partial class ExcelApplication
{
    /// <summary>The look Shape.PickUp took, for Shape.Apply.</summary>
    internal ShapeModel? PickedUp { get; set; }

    /// <summary>Selects objects on the sheet in front: Selection is one of the old drawing objects then, or all of them together.</summary>
    /// <param name="sheet">The sheet, or what the shapes in a chart stand on.</param>
    /// <param name="drawings">The objects.</param>
    /// <param name="replace">Whether they take the place of what was selected, or come to it.</param>
    internal async ValueTask SelectDrawingsAsync(Worksheet sheet, IReadOnlyList<SheetDrawing> drawings, bool replace)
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
        SelectedObject = all is [var one] ? OldObject.Selected(one) : new OldObjects(sheet, all);
        await ValueTask.CompletedTask;
    }

    /// <summary>Objects of a sheet went: what was selected of them is so no longer, and the cells are again.</summary>
    internal void Forget(Worksheet sheet)
    {
        if (SelectedObject is not IDrawn drawn)
            return;
        try
        {
            foreach (var drawing in drawn.Drawings)
                _ = drawing.Index;
        }
        catch (Exception e) when (e is InvalidOperationException or FreeSlate.Vba.VbaException)
        {
            SelectedObject = null;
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
