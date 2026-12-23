namespace FreeSlate.Vba.Dialogs;

/// <summary>A tab as it lies, in the pixels of its control: the cell it has in its row, from which the one in front stands out by two pixels.</summary>
readonly record struct FormTabPlace(FormTab Tab, FormArea Cell);

/// <summary>
/// How the tabs of a tab strip or a multipage lie. Measured in "Tahoma" of 8.25 points, whose lines are 13 pixels high: above and below the page a tab is as wide as its text and
/// 12 pixels, and 17 high, beside it 54 wide and 25 high; buttons are 21 high with 3 pixels between them. Tabs in several rows fill them, and the row with the tab in
/// front lies next to the page.
/// </summary>
static class FormTabsLayout
{
    /// <summary>The space between buttons.</summary>
    const int Gap = 3;

    /// <summary>What the rows of tabs take of the control, up to the line around the page.</summary>
    internal static int HeadOf(FormControl control)
    {
        var tabs = control.Tabs!;
        if (tabs.Style == 2)
            return 0;
        var (deep, rows) = (DepthOf(control), Math.Max(1, RowsOf(control).Count));
        return tabs.Style == 1 ? rows * deep + (rows - 1) * Gap : 2 + rows * deep;
    }

    static bool IsBeside(FormTabs tabs) => tabs.Orientation >= 2;

    /// <summary>How deep a row is: the height of a tab above or below the page, the width of one beside it.</summary>
    static int DepthOf(FormControl control)
    {
        var tabs = control.Tabs!;
        var font = FormFont.Of(control);
        if (IsBeside(tabs))
        {
            if (tabs.FixedWidth > 0)
                return FormSizes.PixelsOf(tabs.FixedWidth);
            // Measured: 54 pixels with lines of 13 pixels, 90 with 23, and as wide as the longest caption where that is wider.
            var widest = 0;
            foreach (var tab in tabs.Items)
                widest = tab.IsShown ? Math.Max(widest, font.Width(tab.Caption)) : widest;
            return Math.Max((int)Math.Round(3.6 * font.Height + 7.2), widest);
        }
        return tabs.FixedHeight > 0 ? FormSizes.PixelsOf(tabs.FixedHeight) : font.Height + (tabs.Style == 1 ? 8 : 4);
    }

    /// <summary>What a tab takes of its row.</summary>
    static int LengthOf(FormControl control, FormTab tab)
    {
        var tabs = control.Tabs!;
        var font = FormFont.Of(control);
        if (IsBeside(tabs))
            return tabs.FixedHeight > 0 ? FormSizes.PixelsOf(tabs.FixedHeight) : font.Height + 12;
        return tabs.FixedWidth > 0 ? FormSizes.PixelsOf(tabs.FixedWidth) : font.Width(tab.Caption) + 12;
    }

    static int RoomOf(FormControl control)
    {
        var (width, height) = FormSizes.SizeOf(control);
        return (IsBeside(control.Tabs!) ? height : width) - (control.Tabs!.Style == 1 ? 0 : 4);
    }

    /// <summary>
    /// The rows of tabs in the order of the tabs. Where they need several, the last rows are full and the first has the rest (measured: of seven tabs of which four have
    /// room, three stand in the first).
    /// </summary>
    static List<List<FormTab>> RowsOf(FormControl control)
    {
        var tabs = control.Tabs!;
        var seen = tabs.Items.Where(t => t.IsShown).ToList();
        if (!tabs.IsMultiRow)
            return [seen];
        var (room, gap) = (RoomOf(control), tabs.Style == 1 ? Gap : 0);
        var rows = new List<List<FormTab>>();
        var (row, used) = (new List<FormTab>(), 0);
        for (var i = seen.Count - 1; i >= 0; i--)
        {
            var length = LengthOf(control, seen[i]);
            if (row.Count > 0 && used + gap + length > room)
            {
                rows.Insert(0, row);
                (row, used) = ([], 0);
            }
            used += length + (row.Count > 0 ? gap : 0);
            row.Insert(0, seen[i]);
        }
        rows.Insert(0, row);
        return rows;
    }

    /// <summary>The tabs that are shown, from the row farthest from the page to the nearest, and whether arrows scroll those that have no room.</summary>
    internal static (List<FormTabPlace> Tabs, bool HasArrows) Of(FormControl control)
    {
        var tabs = control.Tabs!;
        var places = new List<FormTabPlace>();
        if (tabs.Style == 2)
            return (places, false);
        var rows = RowsOf(control);
        var (room, deep, gap, begin) = (RoomOf(control), DepthOf(control), tabs.Style == 1 ? Gap : 0, tabs.Style == 1 ? 0 : 2);
        var hasArrows = !tabs.IsMultiRow && rows[0].Sum(t => LengthOf(control, t) + gap) - gap > room;
        // The row with the tab in front is the one at the page; those behind it in the order go before the first.
        var last = tabs.Style == 1 ? rows.Count - 1 : Math.Max(0, rows.FindIndex(r => tabs.Front != null && r.Contains(tabs.Front)));
        for (var i = 0; i < rows.Count; i++)
        {
            var row = rows[(last + 1 + i) % rows.Count];
            var across = begin;
            var spare = rows.Count > 1 ? Math.Max(0, room - row.Sum(t => LengthOf(control, t) + gap) + gap) : 0;
            var first = hasArrows ? Math.Clamp(tabs.First, 0, row.Count - 1) : 0;
            for (var n = first; n < row.Count; n++)
            {
                var length = LengthOf(control, row[n]) + spare / row.Count + (n < spare % row.Count ? 1 : 0);
                places.Add(new(row[n], Place(control, across, begin + i * (deep + gap), length, deep)));
                across += length + gap;
            }
        }
        return (places, hasArrows);
    }

    /// <summary>A cell by its place along the row and its distance from the edge of the control, on the side where the tabs are.</summary>
    static FormArea Place(FormControl control, int along, int off, int length, int deep)
    {
        var (width, height) = FormSizes.SizeOf(control);
        return control.Tabs!.Orientation switch
        {
            1 => new(along, height - off - deep, length, deep),
            2 => new(off, along, deep, length),
            3 => new(width - off - deep, along, deep, length),
            _ => new(along, off, length, deep),
        };
    }

    /// <summary>The two arrows that scroll tabs without room, at the end of the row (measured: 17 pixels each, right above the page).</summary>
    internal static (FormArea Back, FormArea On) ArrowsOf(FormControl control)
    {
        var (width, height) = FormSizes.SizeOf(control);
        var head = HeadOf(control);
        const int size = FormSizes.Bar;
        return control.Tabs!.Orientation switch
        {
            1 => (new(width - 2 * size, height - head, size, size), new(width - size, height - head, size, size)),
            2 => (new(head - size, height - 2 * size, size, size), new(head - size, height - size, size, size)),
            3 => (new(width - head, height - 2 * size, size, size), new(width - head, height - size, size, size)),
            _ => (new(width - 2 * size, head - size, size, size), new(width - size, head - size, size, size)),
        };
    }
}
