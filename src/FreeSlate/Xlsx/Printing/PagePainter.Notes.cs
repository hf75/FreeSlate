using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// The notes of a page's cells: their boxes over the cells where the sheet shows them (see SheetPainter.Note), and the
/// pages after the sheet's that tell them one below the other (see NotePages).
/// </summary>
sealed partial class PagePainter
{
    /// <summary>The boxes of notes over the page's cells, cut where its drawings are.</summary>
    void Boxes()
    {
        if (rows.Length == 0 || columns.Length == 0 || print.Settings.Draft || !print.PrintedBoxes.Any())
            return;
        var (pageLeft, pageTop, pageRight, pageBottom) = (xs[0] - 4, ys[0] - 4, xs[^1] + 4, ys[^1] + 4);
        double At(double from, double to) => flow.X(from, to - from) + DrawingsAside;
        foreach (var box in print.PrintedBoxes)
        {
            if (Place(device, box, rows, ys, columns, xs, Shift) is not var (left, top, right, bottom, corner))
                continue;
            (left, top, right, bottom) = (Math.Round(left), Math.Round(top), Math.Round(right), Math.Round(bottom));
            var drawn = new List<SceneItem>();
            Note(device.Boxes!, box, At(left, right), top, At(left, right) + right - left, bottom, (flow.X(corner.X), corner.Y), drawn);
            Keep(box.Look.Special != null ? device.Boxes!.Pictures : null);
            items.Add(new ClipItem(At(pageLeft, pageRight) * Pt, pageTop * Pt, (pageRight - pageLeft) * Pt, (pageBottom - pageTop) * Pt, drawn));
        }
    }

    /// <summary>Half of the line stands on each side of the edges; the text of a box without one keeps 8 pixels from them (measured).</summary>
    protected override NoteFrame NoteLine(double? weight)
    {
        if (weight / Pt * print.Scale / 100 is not { } wide)
            return new NoteFrame(0, 0, 8, 8);
        var inside = (int)Math.Round(Math.Round(wide, MidpointRounding.AwayFromZero) / 2, MidpointRounding.AwayFromZero);
        return new NoteFrame(wide / 2, wide / 2, inside, inside);
    }

    protected override int NoteFirst(int inCell, int ascent) => ascent;

    protected override int NoteTurned(int padding) => padding;

    /// <summary>3 pixels beside the cell's edge and 5 below the line above it, at every scale (measured).</summary>
    protected override (double Across, double Down) NoteTip => (3, 5);

    protected override (double Long, double Wide, double Short) NoteHead => (6 / Pt * print.Scale / 100, 6 / Pt * print.Scale / 100, 4 / Pt * print.Scale / 100);

    protected override double NoteShadow(double edge, double points) => edge + Math.Round(points / Pt * print.Scale / 100, MidpointRounding.AwayFromZero);

    /// <summary>The lines of a page of notes, from the left margin on; on a sheet from right to left from the right one.</summary>
    void NotePage(List<NotePages.Line> lines)
    {
        var pitch = NotePages.Pitch(print);
        var column = print.Left + NotePages.Column(print);
        var ascent = Vertical(styles.DefaultFont).Ascent;
        for (var k = 0; k < lines.Count; k++)
        {
            var baseline = print.Top + k * pitch + ascent;
            if (lines[k].Label.Length > 0)
                Written(lines[k].Label, column - NotePages.Blank(print), baseline, atEnd: true);
            Written(lines[k].Text, column, baseline, atEnd: false);
        }
    }
}
