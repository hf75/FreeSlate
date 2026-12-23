using FreeSlate.Rendering;

namespace FreeSlate.Xlsx.Painting;

/// <summary>The entries of a drop-down list that lie open: the first one shown, from 1 on, how many show, and the one marked, 0 for none.</summary>
sealed record OpenedList(int First, int Shown, int Marked);

// What of a control lies where: the painter knows, as it draws there.
sealed partial class ControlPainter
{
    /// <summary>How far from the lines of a group box the box itself lies: a click two pixels beside them meets the cells (measured).</summary>
    const int BoxEdge = 1;

    /// <summary>What of a control whose edges lie at pixels of a screen lies at a place, and of a list which entry, from 1 on.</summary>
    public static (ControlPart Part, int Entry) At(SheetDevice device, SheetControl control, double left, double top, double right, double bottom, double x, double y, OpenedList? opened = null) =>
        new ControlPainter(device, control, ControlPart.None, left, top, right, bottom, opened).PartAt(x, y);

    /// <summary>
    /// How far a bar's thumb, held so many pixels from its beginning, stands between the bar's ends when the mouse is at
    /// a place: 0 to 1; null for a control without a thumb.
    /// </summary>
    public static double? ShareAt(SheetDevice device, SheetControl control, double left, double top, double right, double bottom, double x, double y, double grip, OpenedList? opened = null) =>
        new ControlPainter(device, control, ControlPart.None, left, top, right, bottom, opened).ShareAt(x, y, grip);

    /// <summary>How many pixels behind the beginning of its thumb the mouse is at a place of a control's bar.</summary>
    public static double GripAt(SheetDevice device, SheetControl control, double left, double top, double right, double bottom, double x, double y, OpenedList? opened = null)
    {
        var painter = new ControlPainter(device, control, ControlPart.None, left, top, right, bottom, opened);
        return painter.ThumbNow() is var (begin, at, _, _) ? (painter.Upright ? y : x) - begin - at : 0;
    }

    /// <summary>
    /// Where the entries of a drop-down list lie when it is open: under the control and as wide, or above it where the
    /// window ends before them; each entry as high as in a list box. How Excel draws them could not be measured (they are
    /// a window of their own that only a real mouse opens).
    /// </summary>
    public static (double Left, double Top, double Right, double Bottom) Opened(SheetDevice device, SheetControl control, double left, double top, double right, double bottom, int shown, int window)
    {
        var painter = new ControlPainter(device, control, ControlPart.None, left, top, right, bottom);
        var height = painter.ListFrame + shown * painter.Scaled(ControlListEntry) + 1;
        return painter.bottom + 1 + height > window && painter.top - height > window - painter.bottom - 1 ? (painter.left, painter.top - 1 - height, painter.right, painter.top - 1) : (painter.left, painter.bottom + 1, painter.right, painter.bottom + 1 + height);
    }

    const double ControlListEntry = 13;

    /// <summary>The items of the entries of a drop-down list that lie open.</summary>
    public static List<SceneItem> OpenOnScreen(SheetDevice device, SheetControl control, (double Left, double Top, double Right, double Bottom) box, OpenedList opened)
    {
        var painter = new ControlPainter(device, control, ControlPart.None, box.Left, box.Top, box.Right, box.Bottom, opened);
        painter.List();
        return painter.items;
    }

    (ControlPart Part, int Entry) PartAt(double x, double y)
    {
        if (x < left || x > right + 1 || y < top || y > bottom + 1)
            return (ControlPart.None, 0);
        // The parts of what is turned lie as in a mirror, but not those of a scroll bar.
        if (turned && control.Kind != ControlKind.ScrollBar)
            x = left + right + 1 - x;
        switch (opened != null ? ControlKind.ListBox : control.Kind)
        {
            case ControlKind.GroupBox:
                // Its lines and its title; within it, and behind the title, the mouse meets what lies there.
                var title = Titles();
                return x < left + BoxEdge + 1 || x > right - BoxEdge || y < top + BoxEdge + 1 || y > bottom - BoxEdge || title.Count > 0 && y < top + Scaled(9) && x >= left + Scaled(8) && x < TitleEnd(title)
                    ? (ControlPart.Face, 0) : (ControlPart.None, 0);
            case ControlKind.ListBox:
                var count = control.Items.Count;
                var plan = Plan(count);
                if (x >= plan.Bar - 1 && (opened == null || count > plan.Shown))
                    return (BarAt(y, plan.Top, plan.Bottom, plan.BarEnd - plan.Bar, count > plan.Shown ? plan.Shown / (double)count : null, count > plan.Shown ? plan.First / (double)(count - plan.Shown) : 0), 0);
                for (var i = 0; i < plan.Shown; i++)
                {
                    if (y < this.top + Round(plan.Begin + (i + 1) * plan.Pitch) || i == plan.Shown - 1)
                        return plan.First + i < count ? (ControlPart.Entry, plan.First + i + 1) : (ControlPart.Face, 0);
                }
                return (ControlPart.Face, 0);
            case ControlKind.ScrollBar:
                var upright = !control.Horizontal;
                return (upright ? BarAt(y, top, bottom + 1, right - left, 0, BarShare) : BarAt(x, left, right + 1, bottom - top, 0, BarShare), 0);
            case ControlKind.Spinner:
                return (y < top + (bottom - top + 1) / 2 ? ControlPart.Back : ControlPart.Forth, 0);
            default:
                return (ControlPart.Face, 0);
        }
    }

    /// <summary>What of a bar from a pixel to another lies at a place along it.</summary>
    static ControlPart BarAt(double place, int from, int to, int thick, double? part, double share)
    {
        var arrow = Math.Min(thick + 1, (to - from) / 2);
        if (place < from + arrow)
            return ControlPart.Back;
        if (place >= to - arrow)
            return ControlPart.Forth;
        if (part is not { } shown || ThumbOf(thick, to - from, shown, share) is not var (at, length, _))
            return ControlPart.Face;
        return place < from + at ? ControlPart.PageBack : place < from + at + length ? ControlPart.Thumb : ControlPart.PageForth;
    }

    bool Upright => opened != null || control.Kind != ControlKind.ScrollBar || !control.Horizontal;

    /// <summary>The thumb of the control's bar now: where the bar begins, where on it the thumb does, how long it is, and the room it goes in.</summary>
    (int Begin, int At, int Length, (int Arrow, int Room) Way)? ThumbNow()
    {
        if (opened != null || control.Kind == ControlKind.ListBox)
        {
            var plan = Plan(control.Items.Count);
            var thick = plan.BarEnd - plan.Bar;
            return plan.Count > plan.Shown && ThumbOf(thick, plan.Bottom - plan.Top, plan.Shown / (double)plan.Count, plan.First / (double)(plan.Count - plan.Shown)) is var (at, length, room) ? (plan.Top, at, length, (thick + 1, room)) : null;
        }
        if (control.Kind != ControlKind.ScrollBar)
            return null;
        var (from, to, wide) = Upright ? (top, bottom + 1, right - left) : (left, right + 1, bottom - top);
        return ThumbOf(wide, to - from, 0, BarShare) is var (begins, size, way) ? (from, begins, size, (wide + 1, way)) : null;
    }

    double? ShareAt(double x, double y, double grip) =>
        ThumbNow() is var (begin, _, length, way) && way.Room > length ? Math.Clamp(((Upright ? y : x) - grip - begin - way.Arrow) / (way.Room - length), 0, 1) : null;
}
