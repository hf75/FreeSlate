using System.Xml.Linq;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

/// <summary>Charts moved to other sheets, and to sheets of their own.</summary>
public sealed partial class Chart
{
    /// <summary>
    /// Moves the chart onto another sheet, as Excel's dialog for it does: it keeps its cells, its looks, its place and its size,
    /// and the sheet comes to the front. A sheet of its own that it leaves goes.
    /// </summary>
    public void MoveTo(Worksheet sheet)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        var from = Sheet;
        if (sheet == from)
            return;
        if (sheet.Workbook != from.Workbook)
            throw new InvalidOperationException("A chart is moved within its workbook.");
        if (!sheet.HasCells)
            throw new InvalidOperationException($"{sheet.Name} is no sheet of cells.");
        from.Drawable();
        sheet.Drawable();
        var alone = from.Kind == SheetKind.Chart;
        Drawing = sheet.TakeChart(Drawing, alone);
        if (alone)
            from.Workbook.DeleteSheet(from);
        sheet.Workbook.ActiveSheet = sheet;
    }

    /// <summary>
    /// Moves the chart to a sheet of its own before the one it lay on: a sheet without cells, which comes to the front, shows the
    /// chart alone and prints it as large as its paper.
    /// </summary>
    /// <param name="name">The name of the sheet; null for the one Excel finds: Chart1, Chart2 …</param>
    public Worksheet MoveToNewSheet(string? name = null)
    {
        var from = Sheet;
        from.Drawable();
        if (from.Kind == SheetKind.Chart)
        {
            if (name != null)
                from.Workbook.RenameSheet(from, name);
            return from;
        }
        var made = from.Workbook.AddChartSheet(name, from, Drawing);
        Drawing = made.Drawings[0];
        from.Workbook.ActiveSheet = made;
        return made;
    }
}

public sealed partial class Worksheet
{
    /// <summary>Takes a chart over from another sheet: its part stays, the object that shows it goes over to this one.</summary>
    /// <param name="fresh">Whether the object begins in the size of a new chart: it had none among cells before.</param>
    internal SheetDrawing TakeChart(SheetDrawing moved, bool fresh)
    {
        var (left, top, width, height) = fresh ? (0, 0, 360, 216) : (moved.Left, moved.Top, moved.Width, moved.Height);
        var made = AddObject(Points(left, top, width, height), null, ObjectNames.Chart(Workbook.Culture), (drawing, id, name) => moved.Frame(drawing, id, name, false));
        made.Place(left, top, width, height);
        moved.Release();
        return made;
    }
}
