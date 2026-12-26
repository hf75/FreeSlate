using FreeSlate.Rendering;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The preview of the page breaks, measured at 75, 100, 130 and 200 percent (n-breaks): gray where nothing prints, without
/// gridlines; in the middle of each page its number, under gridlines, fills and texts; over them the lines, blue and as
/// wide at every zoom: three pixels about the gridline around what prints and where a break is set by hand, two up to it
/// where a page is full, there in dashes of nine pixels every twelve, counted from the window's corner.
/// </summary>
sealed partial class WindowPainter
{
    /// <summary>
    /// The size of a page's number: its text takes 35 percent of the page's width, so that "Seite 10" has smaller letters
    /// than "Seite 9", but is no larger than a quarter of the page's height (measured on pages of 48 to 2048 pixels).
    /// </summary>
    const double NumberAcross = 0.35, NumberDown = 0.25;

    /// <summary>The areas that print, as the places of a pane's cells: gridlines show in them alone.</summary>
    static List<WindowRect> Within(PageBreaks breaks, Track rows, Track columns) =>
        [.. breaks.Areas.Select(area => Place(area, rows, columns)).OfType<WindowRect>()];

    /// <summary>Where cells lie in a pane, as far as it shows them: what lies before it or behind it reaches a pixel over its edge.</summary>
    static WindowRect? Place(RangeRef cells, Track rows, Track columns)
    {
        if (rows.Span(cells.Row, cells.LastRow) is not (var top, var bottom) || columns.Span(cells.Column, cells.LastColumn) is not (var left, var right))
            return null;
        (left, right) = (Math.Max(left, columns.Start - 8), Math.Min(right, columns.End + 8));
        (top, bottom) = (Math.Max(top, rows.Start - 8), Math.Min(bottom, rows.End + 8));
        return new WindowRect(left, top, right - left, bottom - top);
    }

    /// <summary>The ground of a pane: gray, white where the sheet prints, with the numbers of its pages.</summary>
    void PageGround(PageBreaks breaks, Track rows, Track columns)
    {
        Rect(columns.Start, rows.Start, columns.Size, rows.Size, colors.Outside);
        foreach (var place in Within(breaks, rows, columns))
            Rect(place.X, place.Y, place.Width, place.Height, colors.Ground);
        var (sheetLeft, sheetTop) = (columns.At[0] - device.Before(columns.Lines[0], rows: false), rows.At[0] - device.Before(rows.Lines[0], rows: true));
        foreach (var (cells, number) in breaks.Pages)
        {
            if (Place(cells, rows, columns) == null)
                continue;
            var (left, right) = (sheetLeft + device.Before(cells.Column, rows: false), sheetLeft + device.Before(cells.LastColumn + 1, rows: false));
            var (top, bottom) = (sheetTop + device.Before(cells.Row, rows: true), sheetTop + device.Before(cells.LastRow + 1, rows: true));
            var text = device.Sheet.Workbook.Culture.Language.PageNumbered(number);
            var size = (int)Math.Round(Math.Min((right - left) * NumberAcross * 1000 / Math.Max(1, device.Widths("Arial", 2, 1000, false, false).Width(text)), (bottom - top) * NumberDown));
            if (size < 2)
                continue;
            var font = device.Sheet.Workbook.Faces.Font("Arial", 2, false, false);
            var widths = device.Widths("Arial", 2, size, false, false, size);
            var wide = widths.Width(text);
            // Centered by its characters' widths across the page, its baseline 0.285 of its size below the middle.
            items.Add(SheetPainter.Text(text, flow.X((left + right - wide) / 2, wide), Math.Round((top + bottom) / 2 + 0.285 * size), widths, font, size, pt, Rgb(colors.PageNumber), false, false));
        }
    }

    /// <summary>The lines of a pane: between pages, then around what prints.</summary>
    void PageLines(PageBreaks breaks, Track rows, Track columns)
    {
        foreach (var line in breaks.Lines)
        {
            if (PageLinePlace(line, rows, columns) is not { } place)
                continue;
            if (line.Kind != PageLineKind.Automatic)
            {
                Rect(place.X, place.Y, place.Width, place.Height, colors.PageBreak);
                continue;
            }
            var (from, to) = line.Rows ? (place.X, place.Right) : (place.Y, place.Bottom);
            for (var dash = Math.Floor(from / 12) * 12; dash < to; dash += 12)
            {
                var (a, b) = (Math.Max(from, dash), Math.Min(to, dash + 9));
                if (b > a)
                    Rect(line.Rows ? a : place.X, line.Rows ? place.Y : a, line.Rows ? b - a : place.Width, line.Rows ? place.Height : b - a, colors.PageBreak);
            }
        }
    }

    /// <summary>The pixels of a line in a pane, as it is laid out; null for one the pane shows nothing of.</summary>
    public static WindowRect? PageLinePlace(PageLine line, Track rows, Track columns)
    {
        if (Place(line.Area, rows, columns) is not { } area || (line.Rows ? rows : columns) is var track && track.Lines.Length == 0)
            return null;
        // The gridline before the first row or column behind it.
        var last = track.Lines[^1];
        if (line.At < track.Lines[0] || line.At > last + 1)
            return null;
        var edge = line.At > last ? track.At[^1] : track.At[track.First(line.At)];
        var (from, wide) = line.Kind == PageLineKind.Automatic ? (edge - 2, 2) : (edge - 2, 3);
        return line.Rows ? new WindowRect(area.X - 2, from, area.Width + 3, wide) : new WindowRect(from, area.Y - 2, wide, area.Height + 3);
    }
}
