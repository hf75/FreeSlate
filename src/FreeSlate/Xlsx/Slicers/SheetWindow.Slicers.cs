using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Slicers;

namespace FreeSlate.Xlsx;

// Slicers and timelines in a window: what of them lies at a place, and what a click, a drag and the wheel do there. All
// of it was measured in the window of Excel 16, with messages of the mouse sent to it, but where it says otherwise.
public sealed partial class SheetWindow
{
    /// <summary>What the window knows of its slicers beside what the file says: where they are scrolled to, which buttons are pressed.</summary>
    readonly SlicerView slicers = new();

    /// <summary>A slicer or a timeline of the window, and where its parts lie in it.</summary>
    readonly record struct SlicerPanel(SheetDrawing Drawing, Slicer? Slicer, SlicerLayout? Buttons, Timeline? Timeline, TimelineLayout? Tiles)
    {
        /// <summary>Whether it answers clicks: one that is locked on a protected sheet does not.</summary>
        public bool Answers => Slicer?.IsHeld != true && Timeline?.IsHeld != true;
    }

    /// <summary>The slicers and timelines the window draws, as it shows them itself; null where the sheet has none.</summary>
    SlicerPanels? PanelsOf(WindowLayout at)
    {
        if (at.Device.Drawings?.Panels is not { } panels)
            return null;
        panels.View = slicers;
        return panels;
    }

    /// <summary>A place of the window as slicers and timelines are laid out: as if their sheet ran from left to right.</summary>
    double LaidOut(double x, bool timeline = false) => Current.Flow is { FromRight: true } flow ? Math.BitDecrement(ScreenPainter.PanelsOf(flow, timeline).X(x)) : x;

    /// <summary>The slicer or the timeline that lies over the other objects at a place, given as it is drawn; null for none. Its parts are laid out (<see cref="LaidOut"/>).</summary>
    SlicerPanel? PanelAt(double x, double y)
    {
        if (x < 0 || y < 0 || x >= width || y >= height)
            return null;
        var at = Current;
        if (PanelsOf(at) is not { } panels || Pane(at, x, y) is not var (rows, columns) || Topmost(at, x, y) is not { Anchor: { } anchor } box || !panels.Has(anchor.Index) || anchor.Index >= Sheet.Drawings.Count)
            return null;
        var (drawing, styles) = (Sheet.Drawings[anchor.Index], Sheet.Workbook.Styles);
        // It lies in a pane, whose cells begin a pixel after the line before them.
        var cells = (columns.At[0] - 1, rows.At[0] - 1);
        if (ScreenPainter.PanelsOf(at.Flow) is { FromRight: true } flow)
            (box.Left, box.Right) = (flow.X(box.Right), flow.X(box.Left));
        try
        {
            if (panels.Slicer(anchor.Index) is { } slicer)
                return new SlicerPanel(drawing, slicer, SlicerFormats.Layout(at.Device, styles, slicer, box.Left, box.Top, box.Right, box.Bottom, 1, cells, slicers), null, null);
            if (panels.Timeline(anchor.Index) is { } timeline)
                return new SlicerPanel(drawing, null, null, timeline, SlicerFormats.Layout(at.Device, styles, timeline, box.Left, box.Top, box.Right, box.Bottom, cells, slicers));
        }
        catch (Exception e) when (e is InvalidDataException or FormatException or InvalidOperationException)
        {
            // Damaged parts: the shape that stands for it is an object like others.
        }
        return null;
    }

    /// <summary>What of a slicer or a timeline lies at a place, where the object there is one.</summary>
    WindowHit PartAt(WindowHit hit, double x, double y)
    {
        if (PanelAt(x, y) is not { } panel)
            return hit;
        x = LaidOut(x, panel.Timeline != null);
        if (panel is { Slicer: { } slicer, Buttons: { } buttons })
        {
            return buttons.HasHeader && SlicerLayout.IsOver(buttons.Several, x, y) ? hit with { Part = WindowPart.SeveralButton }
                : buttons.HasHeader && SlicerLayout.IsOver(buttons.Clear, x, y) ? hit with { Part = WindowPart.ClearButton }
                : OnRefresh(buttons, x, y) ? hit with { Part = WindowPart.RefreshButton }
                : buttons.ItemAt(x, y) is >= 0 and var item ? hit with { Part = WindowPart.SlicerItem, Item = slicer.Items[item] }
                : OnBar(buttons, x, y) ? hit with { Part = WindowPart.ScrollBar }
                : hit;
        }
        var (timeline, tiles) = (panel.Timeline!, panel.Tiles!);
        return timeline.ShowHeader && SlicerLayout.IsOver(tiles.Clear, x, y) ? hit with { Part = WindowPart.ClearButton }
            : Handle(timeline, tiles, x, y) is { } handle ? hit with { Part = WindowPart.TimelineHandle, Day = handle.Day }
            : tiles.TileAt(x, y) is { } tile ? hit with { Part = WindowPart.TimelineTile, Day = tile.Start }
            : OnBar(tiles, x, y) ? hit with { Part = WindowPart.ScrollBar }
            : timeline.ShowTimeLevel && x >= tiles.LevelEnd - 50 * tiles.Unit && x < tiles.ContentRight && y >= tiles.LevelBaseline - 14 * tiles.Unit && y < tiles.LevelBaseline + 6 * tiles.Unit ? hit with { Part = WindowPart.TimelineLevel }
            : hit;
    }

    static bool OnRefresh(SlicerLayout layout, double x, double y) => layout.NoticeButton is var (left, top, right, bottom) && x >= left && x < right && y >= top && y < bottom;

    static bool OnBar(SlicerLayout layout, double x, double y) => layout.HasBar && x >= layout.BarLeft && x < layout.BarRight && y >= layout.ItemsTop && y < layout.ItemsBottom;

    static bool OnBar(TimelineLayout layout, double x, double y) => y >= layout.BarTop && y <= layout.BarBottom && y < layout.Bottom && x >= layout.ContentLeft && x < layout.ContentRight
        && (!layout.ButtonsBeside || x < layout.ContentLeft + layout.ButtonWidth || x >= layout.ContentRight - layout.ButtonWidth);

    /// <summary>The grip of the period chosen at a place: which end it is, and the first or the last day; null for none.</summary>
    static (bool End, DateTime Day)? Handle(Timeline timeline, TimelineLayout layout, double x, double y)
    {
        if (y < layout.TilesTop || y >= layout.TilesBottom || timeline.Cache.Period is not var (first, last))
            return null;
        foreach (var end in new[] { false, true })
        {
            var at = layout.At(((end ? last : first) - layout.First).TotalDays + (end ? 1 : 0));
            if (layout.Handle(at, end) is { } box && x >= box.Left && x < box.Right)
                return (end, end ? last : first);
        }
        return null;
    }

    /// <summary>
    /// Where the mouse is, in the window's pixels; null for nowhere. The slicer's button under it is drawn as its style
    /// says for that, and a timeline has the grips of its period.
    /// </summary>
    public (double X, double Y)? Pointer
    {
        set
        {
            var had = slicers.Pointer.Index;
            slicers.Pointer = value is var (x, y) && PanelAt(x, y) is { Drawing: var drawing, Timeline: var timeline } ? (drawing.Index, LaidOut(x, timeline != null), y) : (-1, 0, 0);
            PointerShows = had >= 0 || slicers.Pointer.Index >= 0;
        }
    }

    /// <summary>Whether the last move of the mouse (<see cref="Pointer"/>) can have changed the picture, so that the window is to be painted anew.</summary>
    public bool PointerShows { get; private set; }

    /// <summary>
    /// Does what a click does on a slicer or a timeline, whose tables are filtered at once: an item is chosen alone, or,
    /// with Ctrl or while the button for several items is pressed, chosen beside the others or not any more; with Shift all
    /// items from the one clicked last are. The button that clears the filter does so, that for several items is pressed or
    /// let go, the scroll bar scrolls, the tile of a timeline is chosen as its period. That of a slicer which is out of date
    /// lets its table show the filter buttons again.
    /// </summary>
    /// <returns>False where nothing of a slicer answers at the place, but the cells or the object as such: its caption is one too, by which it is moved.</returns>
    /// <exception cref="InvalidOperationException">The filter cannot be changed: the sheet of a table is protected, or the items are those of an OLAP source.</exception>
    public bool Click(double x, double y, bool control = false, bool shift = false) => Drag(x, y, x, y, control, shift);

    /// <summary>
    /// Does what the mouse does that is pressed at a place of a slicer or a timeline and let go at another: it chooses all
    /// items or tiles between them, moves an end of the period, or scrolls by the thumb of the scroll bar.
    /// </summary>
    /// <inheritdoc cref="Click"/>
    public bool Drag(double fromX, double fromY, double toX, double toY, bool control = false, bool shift = false) => PanelAt(fromX, fromY) is { Answers: true } panel
        && (panel is { Slicer: { } slicer, Buttons: { } buttons } ? Drag(slicer, buttons, LaidOut(fromX), fromY, LaidOut(toX), toY, control, shift) : Drag(panel.Timeline!, panel.Tiles!, LaidOut(fromX, true), fromY, LaidOut(toX, true), toY));

    /// <summary>
    /// Scrolls what lies at a place as the wheel of the mouse does, three lines a notch, down or, negative, up: the items of a slicer, the list that is open, the entries of an
    /// ActiveX list and a text of several lines in one. Over a form control the wheel scrolls the cells, as in Excel.
    /// </summary>
    /// <returns>False where nothing of that is at the place: the wheel scrolls the cells there.</returns>
    public bool Wheel(double x, double y, int notches)
    {
        if (WheelOpenList(x, y, notches) != null || WheelActiveX(x, y, notches) != null)
            return true;
        if (PanelAt(x, y) is not { Answers: true, Slicer: { } slicer, Buttons: { HasBar: true } layout })
            return false;
        slicers.Scroll(slicer, (int)Math.Clamp(layout.FirstRow + 3L * notches, 0, layout.LastFirstRow));
        return true;
    }

    // ---------------------------------------------------------------- slicers

    bool Drag(Slicer slicer, SlicerLayout layout, double fromX, double fromY, double toX, double toY, bool control, bool shift)
    {
        var cache = slicer.Cache;
        if (layout.HasHeader && SlicerLayout.IsOver(layout.Several, fromX, fromY))
        {
            if (!slicers.Several.Remove(slicer.Name))
                slicers.Several.Add(slicer.Name);
            return true;
        }
        if (layout.HasHeader && SlicerLayout.IsOver(layout.Clear, fromX, fromY))
        {
            if (cache.IsFiltered)
                cache.ClearFilter();
            return true;
        }
        if (OnRefresh(layout, fromX, fromY))
        {
            cache.Refresh();
            return true;
        }
        if (OnBar(layout, fromX, fromY))
        {
            slicers.Scroll(slicer, Math.Clamp(Scrolled(layout, fromY, toY), 0, layout.LastFirstRow));
            return true;
        }
        if (layout.ItemAt(fromX, fromY) is not (>= 0 and var from))
            return false;

        var items = slicer.Items;
        var to = Nearest(layout, toX, toY) is >= 0 and var end ? end : from;
        // The documentation of Excel says of Shift that it chooses the items between; it could not be measured, nor could Ctrl.
        if (shift && slicers.Clicked is var (name, caption) && string.Equals(name, slicer.Name, StringComparison.OrdinalIgnoreCase))
            from = Enumerable.Range(0, items.Count).FirstOrDefault(i => items[i].Caption == caption, from);
        else
            slicers.Clicked = (slicer.Name, items[from].Caption);
        var passed = items.Skip(Math.Min(from, to)).Take(Math.Abs(to - from) + 1).ToHashSet();
        if (!control && !slicers.Several.Contains(slicer.Name))
            cache.Choose(passed);
        else
        {
            // Each item passed is chosen if it was not, and not chosen if it was; where none is left, all are again.
            var chosen = cache.Items.Where(i => i.Chosen != passed.Contains(i)).ToList();
            if (chosen.Count > 0)
                cache.Choose(chosen);
            else
                cache.ClearFilter();
        }
        return true;
    }

    /// <summary>The item in sight that lies nearest to a place; -1 where none is.</summary>
    static int Nearest(SlicerLayout layout, double x, double y)
    {
        var (first, end) = layout.InSight;
        var (found, least) = (-1, double.MaxValue);
        for (var i = first; i < end; i++)
        {
            if (layout.Item(i) is not { } box)
                break;
            var (across, down) = (Math.Max(0, Math.Max(box.Left - x, x - box.Right + 1)), Math.Max(0, Math.Max(box.Top - y, y - box.Bottom + 1)));
            if (across * across + down * down < least)
                (found, least) = (i, across * across + down * down);
        }
        return found;
    }

    /// <summary>The row of items a slicer begins with after its scroll bar was used: an arrow goes a row on, the way beside the thumb as many as are in sight, the thumb goes with the mouse.</summary>
    static int Scrolled(SlicerLayout layout, double from, double to)
    {
        if (from < layout.ItemsTop + layout.ArrowRoom)
            return layout.FirstRow - 1;
        if (from >= layout.ItemsBottom - layout.ArrowRoom)
            return layout.FirstRow + 1;
        if (layout.Thumb is not { } thumb)
            return layout.FirstRow;
        if (from < thumb.Top)
            return layout.FirstRow - layout.WholeRows;
        if (from >= thumb.Bottom)
            return layout.FirstRow + layout.WholeRows;
        var way = layout.ItemsBottom - layout.ItemsTop - 2 * layout.ArrowRoom;
        return (int)Math.Clamp(layout.FirstRow + Math.Round((to - from) * layout.Rows / way), 0, layout.LastFirstRow);
    }

    // ---------------------------------------------------------------- timelines

    bool Drag(Timeline timeline, TimelineLayout layout, double fromX, double fromY, double toX, double toY)
    {
        var cache = timeline.Cache;
        if (timeline.ShowHeader && SlicerLayout.IsOver(layout.Clear, fromX, fromY))
        {
            if (cache.IsFiltered)
            {
                Keep();
                cache.ClearFilter();
            }
            return true;
        }
        // Where the mouse is let go beside the tiles, the first or the last in sight counts.
        var x = Math.Clamp(toX, layout.TilesLeft, Math.Max(layout.TilesLeft, layout.TilesRight - 1));
        if (Handle(timeline, layout, fromX, fromY) is var (atEnd, _))
        {
            // The end goes to the border between two tiles nearest to the mouse, but the tile of the other end stays in the
            // period, which takes in the whole of the tiles it had only a part of (10 August to 20 September becomes August
            // to October where its end is dragged a month on).
            if (fromX != toX && cache.Period is var (first, last))
            {
                Keep();
                var border = layout.Border(x);
                var (start, end) = (TimelineLayout.Start(first, layout.Level), TimelineLayout.Next(TimelineLayout.Start(last, layout.Level), layout.Level));
                if (atEnd)
                    end = Later(border, TimelineLayout.Next(start, layout.Level));
                else
                    start = border < end ? border : TimelineLayout.Start(last, layout.Level);
                cache.SetRange(start, end.AddDays(-1), layout.Level);
            }
            return true;
        }
        if (layout.TileAt(fromX, fromY) is { } from)
        {
            var to = layout.TileAt(x, (layout.TilesTop + layout.TilesBottom) / 2) ?? from;
            Keep();
            cache.SetRange(from.Start <= to.Start ? from.Start : to.Start, Later(from.End, to.End).AddDays(-1), layout.Level);
            return true;
        }
        if (!OnBar(layout, fromX, fromY))
            return false;
        slicers.Scroll(timeline, layout.First.AddDays(Math.Clamp(Scrolled(layout, fromX, toX), 0, Math.Ceiling(layout.LastScrolled))));
        return true;

        static DateTime Later(DateTime a, DateTime b) => a > b ? a : b;

        // What the window shows is what the file says from now on: so the period chosen in it stays where it is.
        void Keep()
        {
            if (slicers.Day(timeline) is { } day)
                timeline.Scroll(day);
        }
    }

    /// <summary>
    /// The first day in sight after the scroll bar was used, counted from the first: an arrow goes to where a tile begins, the
    /// way beside the thumb as many whole tiles on as are in sight, the thumb goes with the mouse.
    /// </summary>
    static double Scrolled(TimelineLayout layout, double from, double to)
    {
        var level = layout.Level;
        var first = layout.First.AddDays(Math.Floor(layout.Scrolled));
        var tile = TimelineLayout.Start(first, level);
        if (from < layout.ContentLeft + layout.ButtonWidth)
            return Day(tile < first ? tile : TimelineLayout.Before(tile, level));
        if (from >= layout.ContentRight - layout.ButtonWidth)
            return Day(TimelineLayout.Next(tile, level));
        if (layout.Thumb is not { } thumb)
            return layout.Scrolled;
        if (from >= thumb.Left && from < thumb.Right)
            return layout.Scrolled + (to - from) * layout.Days / Math.Max(1, layout.InBar(layout.Days) - layout.InBar(0));
        // As many tiles as fit whole, one at least.
        var whole = Math.Max(1, layout.Tiles().Count(t => Day(t.Start) >= layout.Scrolled && Day(t.End) <= layout.Scrolled + layout.InSight));
        for (var i = 0; i < whole; i++)
            tile = from < thumb.Left ? TimelineLayout.Before(tile, level) : TimelineLayout.Next(tile, level);
        return Day(tile);

        double Day(DateTime day) => (day - layout.First).TotalDays;
    }
}
