using System.Xml.Linq;
using FreeSlate.Odf;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// A note as the program draws it that wrote the file: its box stands as far from its cell, or from the range that one begins, as the file says it (measured with LibreOffice 26.8: from the
/// right corner above, wherever the rows print), and is as high as its text needs at least where it grows with that.
/// </summary>
/// <param name="Box">The shape of the box, with its text.</param>
/// <param name="Shade">Its shadow; null for a box without one.</param>
/// <param name="Line">The line to the cell (a:ln), which begins at the box; null for a note without one.</param>
/// <param name="Left">How far the box stands right of the cell's corner, in points.</param>
/// <param name="Top">How far below it.</param>
/// <param name="Height">How high it is, 0 for one that is as high as its text.</param>
/// <param name="Leaves">How the line leaves the box.</param>
sealed record SaidNote(XElement Box, NoteShade? Shade, XElement? Line, double Left, double Top, double Width, double Height, OdfCaption Leaves)
{
    /// <summary>Where the file says it stands, in points from the sheet's corner.</summary>
    public (double Left, double Top)? Place { get; init; }

    /// <summary>
    /// Where it stands with its cell's corner there. One that moved with its cell does not leave the sheet; one that did not stands where the file says, be that above the first row (measured).
    /// </summary>
    public (double Left, double Top) Beside(double x, double y) => (x + Left, y + Top) is var (left, top) && Place is var (across, down) && Math.Abs(left - across) < 0.05 && Math.Abs(top - down) < 0.05
        ? (left, top) : (Math.Max(0, x + Left), Math.Max(0, y + Top));
}

/// <summary>The shadow of a note's box, all lengths in points.</summary>
/// <param name="Fill">Its color (a:solidFill).</param>
/// <param name="Radius">How round the corners of the box are.</param>
sealed record NoteShade(XElement Fill, double Across, double Down, double Radius)
{
    /// <summary>
    /// What of it is seen beside the box, point by point with the box at 0, 0: LibreOffice leaves out the rest even beneath a box without a ground (measured with 26.8).
    /// </summary>
    public List<(double X, double Y)> Beside(double width, double height)
    {
        var box = Outline(width, height);
        var moved = box.ConvertAll(p => (X: p.X + Across, Y: p.Y + Down));
        var count = box.Count;
        // Both go round the same way; what of the shadow lies beyond the box is one stretch of it, and so is what of the box's outline the shadow covers.
        if (Stretch(moved, box, inside: false) is not var (first, last) || Stretch(box, moved, inside: true) is not var (from, to))
            return moved;
        var seen = new List<(double, double)> { Leaving(moved[(first + count - 1) % count], moved[first % count], box) };
        for (var i = first; i <= last; i++)
            seen.Add(moved[i % count]);
        seen.Add(Leaving(moved[(last + 1) % count], moved[last % count], box));
        for (var i = to; i >= from; i--)
            seen.Add(box[i % count]);
        return seen;
    }

    List<(double X, double Y)> Outline(double width, double height)
    {
        var radius = Math.Min(Radius, Math.Min(width, height) / 2);
        if (radius <= 0)
            return [(0, 0), (width, 0), (width, height), (0, height)];
        const int Steps = 16;
        var points = new List<(double, double)>();
        foreach (var (x, y, from) in new[] { (radius, radius, 180), (width - radius, radius, 270), (width - radius, height - radius, 0), (radius, height - radius, 90) })
        {
            for (var i = 0; i <= Steps; i++)
            {
                var (sin, cos) = Math.SinCos((from + 90.0 * i / Steps) * Math.PI / 180);
                points.Add((x + radius * cos, y + radius * sin));
            }
        }
        return points;
    }

    /// <summary>How far a point lies within the edge from one place to the next of an outline that goes round clockwise.</summary>
    static double Within((double X, double Y) a, (double X, double Y) b, (double X, double Y) p) => (b.X - a.X) * (p.Y - a.Y) - (b.Y - a.Y) * (p.X - a.X);

    static bool Holds(List<(double X, double Y)> outline, (double X, double Y) p)
    {
        for (var i = 0; i < outline.Count; i++)
        {
            if (Within(outline[i], outline[(i + 1) % outline.Count], p) < -1e-9)
                return false;
        }
        return true;
    }

    /// <summary>The points of an outline that lie within another, or beyond it, as one run, whose end may be counted on beyond the last; null where that are none or all.</summary>
    static (int First, int Last)? Stretch(List<(double X, double Y)> outline, List<(double X, double Y)> other, bool inside)
    {
        var count = outline.Count;
        var held = outline.ConvertAll(p => Holds(other, p) == inside);
        for (var i = 0; i < count; i++)
        {
            if (!held[i] || held[(i + count - 1) % count])
                continue;
            var last = i;
            while (held[(last + 1) % count])
                last++;
            return (i, last);
        }
        return null;
    }

    /// <summary>Where the way from a point within an outline to one beyond it crosses that.</summary>
    static (double X, double Y) Leaving((double X, double Y) from, (double X, double Y) to, List<(double X, double Y)> outline)
    {
        var share = 1.0;
        for (var i = 0; i < outline.Count; i++)
        {
            var (here, there) = (Within(outline[i], outline[(i + 1) % outline.Count], from), Within(outline[i], outline[(i + 1) % outline.Count], to));
            if (there < -1e-9)
                share = Math.Min(share, Math.Max(0, here) / (Math.Max(0, here) - there));
        }
        return (from.X + (to.X - from.X) * share, from.Y + (to.Y - from.Y) * share);
    }
}
