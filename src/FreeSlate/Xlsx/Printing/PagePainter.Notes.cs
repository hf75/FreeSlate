using System.Globalization;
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
    /// <summary>
    /// The boxes of notes that lie over the page's cells, whole, beyond the page's last row and column and over its margins too; of one beside them not even the arrow to its cell shows (measured
    /// with n-notes and k-notes). One has no arrow where the corner it leads to is not on the page (measured with k-notes3).
    /// </summary>
    void Boxes()
    {
        if (rows.Length == 0 || columns.Length == 0 || print.Settings.Draft)
            return;
        SaidBoxes();
        if (!print.PrintedBoxes.Any())
            return;
        double At(double from, double to) => flow.X(from, to - from) + DrawingsAside;
        foreach (var box in print.PrintedBoxes)
        {
            if (Place(device, box, rows, ys, columns, xs, Shift) is not var (left, top, right, bottom, corner))
                continue;
            (left, top, right, bottom) = (Math.Round(left), Math.Round(top), Math.Round(right), Math.Round(bottom));
            if (left >= xs[^1] || right <= xs[0] || top >= ys[^1] || bottom <= ys[0])
                continue;
            if (corner.X < xs[0] || corner.X > xs[^1] || corner.Y < ys[0] || corner.Y > ys[^1])
                corner = (double.NaN, double.NaN);
            var from = items.Count;
            Note(device.Boxes!, box, At(left, right), top, At(left, right) + right - left, bottom, (flow.X(corner.X), corner.Y), items);
            MetNote(from, box);
            Keep(SheetNotes.IsDrawn(box.Look) ? device.Boxes!.Pictures : null);
        }
    }

    /// <summary>Those that look as in the program that wrote the file, which end with the page's cells as other objects do there.</summary>
    void SaidBoxes()
    {
        if (print.SaidNotes is not { Count: > 0 } notes || device.Boxes?.Drawn is not { } drawings)
            return;
        var any = false;
        foreach (var anchor in notes)
        {
            var (left, top, right, bottom) = Place(device, anchor, rows, ys, columns, xs, DrawingShift);
            // Heads and shadows reach a little further.
            var beyond = 72 / Pt;
            if (double.IsNaN(left + top + right + bottom) || left - beyond > xs[^1] || right + beyond < xs[0] || top - beyond > ys[^1] || bottom + beyond < ys[0])
                continue;
            var drawn = Scaled(drawings, anchor, flow.X(left, right - left) * Pt, top * Pt, (right - left) * Pt, (bottom - top) * Pt);
            if (drawn.Count == 0)
                continue;
            items.Add(new ClipItem(flow.X(xs[0], xs[^1] - xs[0]) * Pt, ys[0] * Pt, (xs[^1] - xs[0]) * Pt, (ys[^1] - ys[0]) * Pt, drawn));
            MetNote(items.Count - 1, anchor.Shape);
            any = true;
        }
        if (any)
            Keep(drawings.Pictures);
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

    protected override double NotePoints(double points) => Math.Round(points / Pt * print.Scale / 100, MidpointRounding.AwayFromZero);

    /// <summary>The line in one, as Excel writes it, so that its corners stay closed.</summary>
    protected override void NoteBorder(double left, double top, double right, double bottom, NoteFrame line, RgbColor color, List<SceneItem> drawn) =>
        drawn.Add(new PathsItem([new PathItem(string.Create(CultureInfo.InvariantCulture, $"M{left * Pt:0.###} {top * Pt:0.###}H{right * Pt:0.###}V{bottom * Pt:0.###}H{left * Pt:0.###}Z"), null, color, (line.Out + line.In) * Pt)]));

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
            var from = items.Count;
            if (lines[k].Label.Length > 0)
                Written(lines[k].Label, column - NotePages.Blank(print), baseline, atEnd: true);
            Written(lines[k].Text, column, baseline, atEnd: false);
            MetNote(from, (page, k));
        }
    }
}
