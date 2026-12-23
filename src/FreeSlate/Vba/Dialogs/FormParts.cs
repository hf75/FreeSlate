using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba.Dialogs;

/// <summary>A scroll bar as it lies in its control: its place, how long the buttons at its ends are, and the thumb between them (0 long where there is none).</summary>
readonly record struct FormBarPlace(FormArea Area, bool IsAcross, int First, int Last, int ThumbAt, int Thumb)
{
    public FormArea FirstButton => IsAcross ? Area with { Width = First } : Area with { Height = First };

    public FormArea LastButton => IsAcross ? new(Area.Right - Last, Area.Y, Last, Area.Height) : new(Area.X, Area.Bottom - Last, Area.Width, Last);

    public FormArea ThumbArea => IsAcross ? new(Area.X + First + ThumbAt, Area.Y, Thumb, Area.Height) : new(Area.X, Area.Y + First + ThumbAt, Area.Width, Thumb);

    public int Track => (IsAcross ? Area.Width : Area.Height) - First - Last;
}

/// <summary>What of a control lies where: its scroll bars, and the part at a place, for drawing and for the mouse.</summary>
static class FormParts
{
    /// <summary>The least length of a thumb (measured).</summary>
    const int LeastThumb = 11;

    static int ButtonOf(int length) => Math.Min(FormSizes.Bar, length / 2);

    /// <summary>
    /// The bar beside something that is scrolled: the thumb has the share of the track that what is seen has of the whole (measured, cut to whole pixels), and none
    /// where nothing is to scroll.
    /// </summary>
    static FormBarPlace Beside(FormArea area, bool isAcross, double seen, double all, double at)
    {
        var length = isAcross ? area.Width : area.Height;
        var button = ButtonOf(length);
        var track = length - 2 * button;
        if (all <= seen || track < LeastThumb)
            return new(area, isAcross, button, button, 0, 0);
        var thumb = Math.Clamp((int)(track * seen / all), LeastThumb, track);
        return new(area, isAcross, button, button, (int)Math.Clamp((track - thumb) * at / (all - seen), 0, track - thumb), thumb);
    }

    /// <summary>
    /// The control ScrollBar: the thumb is to the track as LargeChange to the whole range, and as long as a button where that comes to nothing or ProportionalThumb is
    /// off (measured: 17 pixels for 1 of 32767, 11 at least otherwise).
    /// </summary>
    static FormBarPlace Alone(FormControl control)
    {
        var bar = control.Bar!;
        var (width, height) = FormSizes.SizeOf(control);
        var area = new FormArea(0, 0, width, height);
        var isAcross = bar.IsHorizontal;
        var length = isAcross ? width : height;
        if (control.Kind == VbaControlKind.SpinButton)
            return new(area, isAcross, length / 2, length - length / 2, 0, 0);
        var button = ButtonOf(length);
        var track = length - 2 * button;
        var range = Math.Abs((double)bar.Max - bar.Min);
        if (range == 0 || track < LeastThumb)
            return new(area, isAcross, button, button, 0, 0);
        var share = track * Math.Abs((double)bar.LargeChange) / (range + Math.Abs((double)bar.LargeChange) + 1);
        var thumb = Math.Min(track, !bar.IsProportional || share < 0.5 ? FormSizes.Bar : Math.Max(LeastThumb, (int)share));
        return new(area, isAcross, button, button, (int)((track - thumb) * Math.Abs((double)bar.Value - bar.Min) / range), thumb);
    }

    /// <summary>The scroll bars a control shows, in its own pixels; those of the list a combo box has dropped in the list's.</summary>
    internal static (FormBarPlace? Down, FormBarPlace? Across) BarsOf(FormControl control, bool isDropped = false)
    {
        if (control.Bar is { } bar)
            return bar.IsHorizontal ? (null, Alone(control)) : (Alone(control), null);
        const int size = FormSizes.Bar;
        if (control.View is { } view)
        {
            var (hasAcross, hasDown) = FormSizes.BarsOf(control);
            if (!hasAcross && !hasDown)
                return default;
            var inside = FormSizes.Inside(control);
            var (width, height) = FormSizes.InsideMeasure(control);
            return (hasDown ? Beside(new(view.VerticalScrollBarSide == 1 ? inside.X - size : inside.Right, inside.Y, size, inside.Height), false, height, view.ScrollHeight, view.ScrollTop) : null,
                hasAcross ? Beside(new(inside.X, inside.Bottom, inside.Width, size), true, width, view.ScrollWidth, view.ScrollLeft) : null);
        }
        if (control.Rows is { } rows && (control.Edit == null || isDropped))
        {
            var list = FormSizes.ListOf(control);
            var (hasAcross, hasDown) = isDropped ? (false, FormSizes.DroppedOf(control).HasBar) : FormSizes.ListBarsOf(control);
            // Beside the headings the bar goes on (measured).
            var heads = isDropped ? 0 : FormSizes.HeadsOf(control);
            return (hasDown ? Beside(new(list.Right, list.Y - heads, size, list.Height + heads), false, rows.Seen, rows.Items.Count, rows.Top) : null,
                hasAcross ? Beside(new(list.X, list.Bottom, list.Width, size), true, list.Width, FormSizes.WidthOfRows(control), rows.ScrollX) : null);
        }
        if (control.Edit is { } edit)
        {
            var (hasAcross, hasDown) = FormSizes.TextBarsOf(control);
            if (!hasAcross && !hasDown)
                return default;
            var (width, height) = FormSizes.SizeOf(control);
            var border = FormSizes.BorderOf(control);
            var room = FormSizes.TextOf(control);
            var (wide, high) = (width - 2 * border - (hasDown ? size : 0), height - 2 * border - (hasAcross ? size : 0));
            return (hasDown ? Beside(new(width - border - size, border, size, high), false, Math.Max(1, room.Height / FormFont.Of(control).Height), edit.Lines.Count, edit.FirstLine) : null,
                hasAcross ? Beside(new(border, height - border - size, wide, size), true, room.Width, edit.Widest + 1, edit.ScrollX) : null);
        }
        return default;
    }

    static FormPart OfBar(FormBarPlace? place, int x, int y)
    {
        if (place is not { } bar || !bar.Area.Has(x, y))
            return FormPart.None;
        var part = bar.FirstButton.Has(x, y) ? FormPart.Up : bar.LastButton.Has(x, y) ? FormPart.Down : bar.Thumb == 0 ? FormPart.None
            : bar.ThumbArea.Has(x, y) ? FormPart.Thumb : (bar.IsAcross ? x < bar.ThumbArea.X : y < bar.ThumbArea.Y) ? FormPart.PageUp : FormPart.PageDown;
        return part == FormPart.None || !bar.IsAcross ? part : part + (FormPart.Left - FormPart.Up);
    }

    static FormPart OfBars((FormBarPlace? Down, FormBarPlace? Across) bars, int x, int y) => OfBar(bars.Down, x, y) is not FormPart.None and var part ? part : OfBar(bars.Across, x, y);

    /// <summary>The part of a control at a place of the window; with the number of a row or a tab.</summary>
    internal static FormPart Of(FormControl control, int x, int y, out int index)
    {
        index = -1;
        (x, y) = FormSizes.Own(control, x, y);
        var bars = BarsOf(control);
        if (bars.Down is { } down && down.Area.Has(x, y) || bars.Across is { } across && across.Area.Has(x, y))
            return OfBars(bars, x, y);
        if (control.Tabs is { } tabs)
        {
            var (places, hasArrows) = FormTabsLayout.Of(control);
            if (hasArrows && FormTabsLayout.ArrowsOf(control) is var (back, on) && (back.Has(x, y) || on.Has(x, y)))
                return back.Has(x, y) ? FormPart.Left : FormPart.Right;
            // The tab in front stands out over its neighbors.
            foreach (var (tab, cell) in places)
            {
                if (cell.Within(tab == tabs.Front && tabs.Style == 0 ? -2 : 0).Has(x, y) && (index < 0 || tab == tabs.Front))
                    index = tabs.Items.IndexOf(tab);
            }
            return index < 0 ? FormPart.None : FormPart.Tab;
        }
        if (control.Edit != null)
            return FormSizes.HasDropButton(control) && FormSizes.DropOf(control).Has(x, y) || control.Rows is { Style: 2 } ? FormPart.Drop : FormPart.Text;
        return control.Rows != null ? RowAt(control, x, y, out index) : FormPart.Whole;
    }

    static FormPart RowAt(FormControl control, int x, int y, out int row)
    {
        var list = FormSizes.ListOf(control);
        row = -1;
        if (!list.Has(x, y))
            return FormPart.None;
        row = control.Rows!.Top + (y - list.Y) / FormSizes.RowOf(control);
        if (row < control.Rows.Items.Count)
            return FormPart.Row;
        row = -1;
        return FormPart.None;
    }

    /// <summary>The part of the list a combo box has dropped, at a place of the window.</summary>
    internal static FormPart InDropped(FormControl control, int x, int y, out int row)
    {
        (x, y) = OwnOfList(control, x, y);
        row = -1;
        var bars = BarsOf(control, true);
        return bars.Down is { } down && down.Area.Has(x, y) ? OfBars(bars, x, y) : RowAt(control, x, y, out row);
    }

    static (int X, int Y) OwnOfList(FormControl control, int x, int y)
    {
        var (list, scale) = (FormSizes.ListInWindow(control), FormSizes.Placed(control).Scale);
        return ((int)Math.Floor((x - list.X + 0.5) / scale), (int)Math.Floor((y - list.Y + 0.5) / scale));
    }

    /// <summary>The place in the text nearest to one in the window.</summary>
    internal static int TextIndex(FormControl control, int x, int y)
    {
        (x, y) = FormSizes.Own(control, x, y);
        var (area, edit) = (FormSizes.TextOf(control), control.Edit!);
        var line = edit.IsMultiLine ? Math.Clamp(edit.FirstLine + (int)Math.Floor((y - area.Y) / (double)FormFont.Of(control).Height), 0, edit.Lines.Count - 1) : 0;
        return edit.IndexAt(line, x - area.X - edit.Offset(line) + edit.ScrollX);
    }

    static FormBarPlace? Pulled(FormControl control, bool isAcross, bool isDropped) => isAcross ? BarsOf(control, isDropped).Across : BarsOf(control, isDropped).Down;

    static int Along(FormControl control, bool isAcross, int x, int y, bool isDropped)
    {
        (x, y) = isDropped ? OwnOfList(control, x, y) : FormSizes.Own(control, x, y);
        return isAcross ? x : y;
    }

    /// <summary>How far from the beginning of the thumb the mouse took it.</summary>
    internal static int GripOf(FormControl control, bool isAcross, int x, int y, bool isDropped) =>
        Pulled(control, isAcross, isDropped) is { } bar ? Along(control, isAcross, x, y, isDropped) - (isAcross ? bar.ThumbArea.X : bar.ThumbArea.Y) : 0;

    /// <summary>How far along its way the thumb stands when the mouse pulls it to a place: 0 at the beginning, 1 at the end.</summary>
    internal static double ShareOf(FormControl control, bool isAcross, int x, int y, int grip, bool isDropped)
    {
        if (Pulled(control, isAcross, isDropped) is not { } bar || bar.Track <= bar.Thumb)
            return 0;
        var at = Along(control, isAcross, x, y, isDropped) - grip - (isAcross ? bar.Area.X : bar.Area.Y) - bar.First;
        return Math.Clamp(at / (double)(bar.Track - bar.Thumb), 0, 1);
    }
}
