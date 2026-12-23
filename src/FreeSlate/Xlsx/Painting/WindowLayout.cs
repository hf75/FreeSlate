using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// A run of rows or of columns in a window: those that take room, where each begins and where the last ends, in the
/// window's pixels. What lies before Start and after End is cut off.
/// </summary>
sealed record Track(int Start, int End, int[] Lines, int[] At)
{
    public int Size => End - Start;

    /// <summary>The index of the line a place lies in; -1 for none.</summary>
    public int Find(double place)
    {
        if (place < Start || place >= End || Lines.Length == 0 || place >= At[^1])
            return -1;
        var i = Array.BinarySearch(At, (int)Math.Floor(place));
        if (i < 0)
            i = ~i - 1;
        // Of lines without size at the same place the last is the one that takes the room.
        while (i + 1 < Lines.Length && At[i + 1] == At[i])
            i++;
        return i;
    }

    /// <summary>
    /// Where a run of lines begins and ends in the track, a line that lies before those shown at minus and one behind
    /// them at plus infinity; null where the track shows none of them.
    /// </summary>
    public (double From, double To)? Span(int first, int last)
    {
        if (Lines.Length == 0 || last < Lines[0] || first > Lines[^1])
            return null;
        var from = first < Lines[0] ? double.NegativeInfinity : At[First(first)];
        var to = last > Lines[^1] ? double.PositiveInfinity : At[First(last + 1)];
        return to > from ? (from, to) : null;
    }

    /// <summary>The index of the first of the track's lines from a line on.</summary>
    public int First(int line)
    {
        var i = Array.BinarySearch(Lines, line);
        return i < 0 ? ~i : i;
    }

    /// <summary>Lays lines one after the other from a place on, the first of them scrolled out by an offset, until the end.</summary>
    public static Track Lay(int first, int last, int start, int end, int offset, Func<int, int> size, bool hidden)
    {
        var (lines, at) = (new List<int>(), new List<int>());
        var place = start - offset;
        for (var i = first; i <= last && place < end; i++)
        {
            var own = size(i);
            if (own == 0 && !hidden)
                continue;
            lines.Add(i);
            at.Add(place);
            place += own;
        }
        at.Add(place);
        return new Track(start, end, [.. lines], [.. at]);
    }
}

/// <summary>A group of an outline: a run of lines at its level or deeper, and the line that stands for them; -1 where that lies outside the sheet.</summary>
readonly record struct OutlineGroup(int Level, int First, int Last, int Summary);

/// <summary>The outline of a sheet's rows or of its columns: the level of each line up to the last one in a group, and the groups.</summary>
sealed class SheetOutline
{
    public int[] Levels { get; }

    /// <summary>The deepest level; 0 for lines without groups.</summary>
    public int Deepest { get; }

    /// <summary>Whether the line that stands for a group comes after it.</summary>
    public bool After { get; }

    public List<OutlineGroup> Groups { get; } = [];

    public SheetOutline(int[] levels, bool after, int count)
    {
        (Levels, After, Deepest) = (levels, after, levels.DefaultIfEmpty(0).Max());
        for (var level = 1; level <= Deepest; level++)
        {
            for (var i = 0; i < levels.Length; i++)
            {
                if (levels[i] < level)
                    continue;
                var last = i;
                while (last + 1 < levels.Length && levels[last + 1] >= level)
                    last++;
                Groups.Add(new OutlineGroup(level, i, last, after ? last + 1 < count ? last + 1 : -1 : i - 1));
                i = last;
            }
        }
    }

    public int Level(int line) => line < Levels.Length ? Levels[line] : 0;

    /// <summary>The group of a level a line stands for.</summary>
    public OutlineGroup? Of(int line, int level)
    {
        foreach (var group in Groups)
        {
            if (group.Summary == line && group.Level == level)
                return group;
        }
        return null;
    }
}

/// <summary>
/// The way a sheet's columns run in a window or on a page of a width. A sheet from right to left is laid out as one from
/// left to right and turned round only where something is drawn, looked for or told: Excel's window of such a sheet is
/// the mirror image of the other's to the pixel, its lines, frames, marks and buttons, the borders "left" and "right" and
/// the dashes along them; texts, pictures, gradients and patterns stand in the turned places as they are.
/// </summary>
readonly record struct SheetFlow(bool FromRight, double Width)
{
    /// <summary>Where something so wide begins from the left that is laid out at a place.</summary>
    public double X(double x, double width = 0) => FromRight ? Width - x - width : x;

    /// <summary>What the column at the right of another has more: one, or one less.</summary>
    public int Step => FromRight ? -1 : 1;
}

/// <summary>
/// How a sheet's window is divided (all in its pixels): beside and above the headings the outlines of the rows and the
/// columns, then the headings, then the cells in one pane or, where rows or columns are frozen or the window is split,
/// in two or four. All of it is laid out as if the columns ran from left to right (see <see cref="Flow"/>).
/// </summary>
sealed class WindowLayout
{
    /// <summary>The way the columns run: what turns the places of a sheet from right to left round.</summary>
    public SheetFlow Flow => new(View.RightToLeft, Width);

    /// <summary>The bar between the panes of a split window: a light pixel and three of a darker gray.</summary>
    public const int Bar = 4;

    public required ScreenDevice Device { get; init; }
    public required SheetView View { get; init; }
    public required int Width { get; init; }
    public required int Height { get; init; }

    /// <summary>The room of the outlines: that of the rows before the headings, that of the columns above them.</summary>
    public required int Left { get; init; }
    public required int Top { get; init; }

    public required int HeadingWidth { get; init; }
    public required int HeadingHeight { get; init; }

    /// <summary>The panes' rows from the top and columns from the left.</summary>
    public required Track[] Rows { get; init; }
    public required Track[] Columns { get; init; }

    /// <summary>Whether the panes stand beside each other because the window is split, not because rows or columns are frozen.</summary>
    public required bool Split { get; init; }

    /// <summary>The pages where the window shows the page layout: Rows and Columns are then those of each page.</summary>
    public PageLayout? Pages { get; init; }

    /// <summary>The pages of the sheet where the window shows its page breaks.</summary>
    public PageBreaks? Breaks => View.Mode == SheetViewMode.PageBreaks ? Device.Breaks : null;

    public int CellsLeft => Left + HeadingWidth;
    public int CellsTop => Top + HeadingHeight;

    /// <summary>The size of the outlines' buttons, and how far apart those of two levels are: a pixel less than a line of the default font is high.</summary>
    public int Unit => UnitOf(Device);

    /// <summary>The size of the outlines' buttons on a device.</summary>
    public static int UnitOf(ScreenDevice device) => device.ZoomedLine(device.Sheet.Workbook.Styles.DefaultFont) - 1;

    /// <summary>How much room the outline of rows or columns takes beside (or above) the headings: a column for each level and one more, and five pixels.</summary>
    public static int Room(SheetOutline outline, int unit) => outline.Deepest == 0 ? 0 : (outline.Deepest + 1) * unit + 5;

    /// <summary>Where the buttons and lines of an outline's level begin.</summary>
    public int Level(int level) => 2 + Unit * (level - 1);

    /// <summary>The button of a group in its outline: where along the lines it begins; null where the line that stands for the group is not shown.</summary>
    public int? Button(OutlineGroup group, Track track)
    {
        var i = group.Summary < 0 ? track.Lines.Length : track.First(group.Summary);
        if (i == track.Lines.Length || track.Lines[i] != group.Summary || track.At[i + 1] == track.At[i])
            return null;
        return track.At[i] + (track.At[i + 1] - 1 - track.At[i] - Unit) / 2;
    }

    /// <summary>Whether all lines of a group are hidden: its button then opens it.</summary>
    public static bool Closed(OutlineGroup group, Func<int, int> size)
    {
        for (var i = group.First; i <= group.Last; i++)
        {
            if (size(i) > 0)
                return false;
        }
        return true;
    }
}
