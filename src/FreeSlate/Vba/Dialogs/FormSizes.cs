using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba.Dialogs;

/// <summary>A rectangle of whole pixels.</summary>
readonly record struct FormArea(int X, int Y, int Width, int Height)
{
    public int Right => X + Width;
    public int Bottom => Y + Height;

    public bool Has(int x, int y) => x >= X && x < Right && y >= Y && y < Bottom;

    public FormArea Within(int by) => new(X + by, Y + by, Math.Max(0, Width - 2 * by), Math.Max(0, Height - 2 * by));

    public FormArea At(int x, int y) => this with { X = X + x, Y = Y + y };
}

/// <summary>
/// Where everything lies in a control, in pixels at 96 to the inch: MSForms keeps places in hundredths of a millimeter and draws in whole pixels. The numbers were
/// read off pictures of Excel's dialogs (tests/corpus/xlsx/questions/dialogs/looks.bas).
/// </summary>
static class FormSizes
{
    /// <summary>The width of a scroll bar and the length of its buttons.</summary>
    internal const int Bar = 17;

    internal static int PixelsOf(int measure) => (int)Math.Round(measure * 96 / 2540.0, MidpointRounding.AwayFromZero);

    internal static int PixelsOf(int measure, int zoom) => zoom == 100 ? PixelsOf(measure) : (int)Math.Round(measure * 96 / 2540.0 * zoom / 100, MidpointRounding.AwayFromZero);

    internal static int MeasureOf(int pixels) => (int)Math.Round(pixels * 2540 / 96.0, MidpointRounding.AwayFromZero);

    internal static double PointsOf(int pixels) => pixels * 0.75;

    /// <summary>The zoom the controls in a holder are drawn with: that of the holder and of all it stands in.</summary>
    internal static int ZoomIn(FormControl? holder)
    {
        var zoom = 100.0;
        for (; holder != null; holder = holder.Holder)
            zoom = zoom * (holder.View?.Zoom ?? 100) / 100;
        return (int)Math.Round(zoom);
    }

    internal static int ZoomOf(FormControl control) => ZoomIn(control.Holder);

    /// <summary>Where a control stands in what holds it.</summary>
    internal static FormArea Of(FormControl control)
    {
        var zoom = ZoomOf(control);
        if (control.Kind == VbaControlKind.Form)
            return new(0, 0, PixelsOf(control.Width), PixelsOf(control.Height));
        if (control.Kind == VbaControlKind.Page && control.Holder is { } owner)
            return ClientOf(owner);
        return new(PixelsOf(control.X, zoom), PixelsOf(control.Y, zoom), PixelsOf(control.Width, zoom), PixelsOf(control.Height, zoom));
    }

    /// <summary>The width of a control's border: two pixels for an effect, one for a line.</summary>
    internal static int BorderOf(FormControl control) => control.Kind switch
    {
        VbaControlKind.CheckBox or VbaControlKind.OptionButton or VbaControlKind.CommandButton or VbaControlKind.ToggleButton or VbaControlKind.Page => 0,
        _ => control.SpecialEffect != 0 ? 2 : control.BorderStyle,
    };

    /// <summary>The size of what a dialog, a frame or a page has inside, in its own pixels: without its border and the scroll bars it shows.</summary>
    internal static (int Width, int Height) Inside(FormControl holder)
    {
        var area = Of(holder);
        var border = BorderOf(holder);
        var (bars, _) = BarsOf(holder, area.Width - 2 * border, area.Height - 2 * border - HeadOf(holder));
        return (Math.Max(0, area.Width - 2 * border - (bars.Vertical ? Bar : 0)), Math.Max(0, area.Height - 2 * border - HeadOf(holder) - (bars.Horizontal ? Bar : 0)));
    }

    /// <summary>What the caption of a frame takes of its height beyond the border.</summary>
    internal static int HeadOf(FormControl holder) => holder is { Kind: VbaControlKind.Frame, Caption.Length: > 0 } ? Math.Max(0, FormFont.Of(holder).Height / 2 + 1 - BorderOf(holder)) : 0;

    /// <summary>
    /// The scroll bars a holder shows: those it has, always where KeepScrollBarsVisible says so, else as long as there is something to scroll.
    /// </summary>
    internal static ((bool Horizontal, bool Vertical) Shown, bool _) BarsOf(FormControl holder, int width, int height)
    {
        var view = holder.View!;
        var (across, down) = (PixelsOf(view.ScrollWidth) > width, PixelsOf(view.ScrollHeight) > height);
        return (((view.ScrollBars & 1) != 0 && ((view.KeepScrollBarsVisible & 1) != 0 || across), (view.ScrollBars & 2) != 0 && ((view.KeepScrollBarsVisible & 2) != 0 || down)), false);
    }

    /// <summary>Where the inside of a holder begins in the holder's own area.</summary>
    internal static (int X, int Y) OriginOf(FormControl holder)
    {
        var border = BorderOf(holder);
        var side = holder.View is { VerticalScrollBarSide: 1 } && BarsOf(holder, 0, 0).Shown.Vertical ? Bar : 0;
        return (border + side, border + HeadOf(holder));
    }

    /// <summary>The place of a control in the window of its dialog.</summary>
    internal static FormArea InWindow(FormControl control)
    {
        var area = Of(control);
        for (var holder = control.Holder; holder != null; holder = holder.Holder)
        {
            if (holder.View is { } view)
            {
                var (x, y) = OriginOf(holder);
                area = area.At(x - PixelsOf(view.ScrollLeft), y - PixelsOf(view.ScrollTop));
            }
            var own = Of(holder);
            if (holder.Kind != VbaControlKind.Form)
                area = area.At(own.X, own.Y);
        }
        return area;
    }

    // ---------------------------------------------------------------- texts

    /// <summary>The room of the text in a text box or a combo box, in the control's own pixels.</summary>
    internal static FormArea TextOf(FormControl control)
    {
        var area = Of(control);
        var border = BorderOf(control);
        var edit = control.Edit!;
        var margin = edit.HasSelectionMargin ? TextMargin : TextEdge;
        var right = HasDropButton(control) ? Bar : 0;
        var (across, down) = TextBarsOf(control);
        return new(border + margin, border + TextTop, Math.Max(1, area.Width - 2 * border - margin - TextEdge - right - (down ? Bar : 0)), Math.Max(1, area.Height - 2 * border - 2 * TextTop - (across ? Bar : 0)));
    }

    /// <summary>What lies between the border and a text: at the left with the margin to select lines in, at the left without it and at the right, and above.</summary>
    internal const int TextMargin = 7, TextEdge = 4, TextTop = 2;

    /// <summary>The scroll bars of a text box: it shows them only while it has the focus (measured), and only where it has something to scroll.</summary>
    internal static (bool Across, bool Down) TextBarsOf(FormControl control)
    {
        if (control.Edit is not { ScrollBars: not 0 } edit || control.Rows != null || !control.HasFocus)
            return default;
        return ((edit.ScrollBars & 1) != 0 && (!edit.IsMultiLine || !control.WordWrap), (edit.ScrollBars & 2) != 0 && edit.IsMultiLine);
    }

    internal static bool HasDropButton(FormControl control) => control.Edit is { } edit && (control.Kind is VbaControlKind.ComboBox or VbaControlKind.RefEdit)
        && (edit.ShowDropButtonWhen == 2 || edit.ShowDropButtonWhen == 1 && control.HasFocus);

    // ---------------------------------------------------------------- lists

    /// <summary>The height of a row: that of the font, more with the signs of the option style (measured: 13 and 17 pixels).</summary>
    internal static int RowOf(FormControl control) => FormFont.Of(control).Height is var height && control.Rows!.ListStyle == 1 ? Math.Max(height, 13) + 4 : height;

    internal static int RowsSeen(FormControl control) => control.Rows is { } rows && control.Edit != null
        ? Math.Max(1, Math.Min(rows.ListRows, rows.Items.Count))
        : Math.Max(1, ListOf(control).Height / Math.Max(1, RowOf(control)));

    /// <summary>The room of a list box's rows, in its own pixels: inside of the border, below the headings, without the scroll bars.</summary>
    internal static FormArea ListOf(FormControl control)
    {
        var area = Of(control);
        var border = BorderOf(control);
        var (across, down) = ListBarsOf(control);
        var head = HeadsOf(control);
        return new(border, border + head, Math.Max(0, area.Width - 2 * border - (down ? Bar : 0)), Math.Max(0, area.Height - 2 * border - head - (across ? Bar : 0)));
    }

    internal static int HeadsOf(FormControl control) => control.Rows!.HasHeads ? FormFont.Of(control).Height + 2 : 0;

    internal static (bool Across, bool Down) ListBarsOf(FormControl control)
    {
        var area = Of(control);
        var border = BorderOf(control);
        var (width, height) = (area.Width - 2 * border, area.Height - 2 * border - HeadsOf(control));
        var row = Math.Max(1, RowOf(control));
        var down = control.Rows!.Items.Count > Math.Max(1, height / row);
        var across = ColumnsOf(control, width - (down ? Bar : 0)).Sum() > width - (down ? Bar : 0);
        if (across && !down)
            down = control.Rows.Items.Count > Math.Max(1, (height - Bar) / row);
        return (across, down);
    }

    /// <summary>The least width a column without one takes: 72 points (measured: a list 66 points wide gets a scroll bar for its one column).</summary>
    const int LeastColumn = 96;

    /// <summary>The widths of the columns of a list in pixels: those given, the others share what is left.</summary>
    internal static int[] ColumnsOf(FormControl control, int room)
    {
        var rows = control.Rows!;
        var count = rows.ColumnCount < 0 ? rows.Width : Math.Max(1, rows.ColumnCount);
        var widths = new int[Math.Min(count, 1000)];
        var zoom = ZoomOf(control);
        var (left, open) = (room, 0);
        for (var i = 0; i < widths.Length; i++)
        {
            widths[i] = i < rows.Widths.Length && rows.Widths[i] >= 0 ? PixelsOf(rows.Widths[i], zoom) : -1;
            if (widths[i] >= 0)
                left -= widths[i];
            else
                open++;
        }
        for (var i = 0; i < widths.Length; i++)
        {
            if (widths[i] >= 0)
                continue;
            widths[i] = Math.Max(control.Edit != null ? 0 : LeastColumn, left / open);
            left -= widths[i];
            open--;
        }
        return widths;
    }

    // ---------------------------------------------------------------- tabs

    /// <summary>The place of the page or of what stands in the place of one, in the control's own pixels.</summary>
    internal static FormArea ClientOf(FormControl control)
    {
        var area = Of(control);
        var tabs = control.Tabs!;
        if (tabs.Style == 2)
            return new(0, 0, area.Width, area.Height);
        var head = FormTabsLayout.HeadOf(control);
        return tabs.Orientation switch
        {
            1 => new(2, 2, Math.Max(0, area.Width - 4), Math.Max(0, area.Height - head - 2)),
            2 => new(head, 2, Math.Max(0, area.Width - head - 2), Math.Max(0, area.Height - 4)),
            3 => new(2, 2, Math.Max(0, area.Width - head - 2), Math.Max(0, area.Height - 4)),
            _ => new(2, head, Math.Max(0, area.Width - 4), Math.Max(0, area.Height - head - 2)),
        };
    }

    // ---------------------------------------------------------------- sizes that follow

    /// <summary>
    /// The size that follows from what a control shows: of one that sizes itself (AutoSize), and the height of a text box or a list of whole lines (IntegralHeight).
    /// </summary>
    internal static void Fit(FormControl control)
    {
        if (control.AutoSize)
        {
            var (width, height) = Wanted(control);
            (control.Width, control.Height) = (MeasureOf(width), MeasureOf(height));
        }
    }

    static (int Width, int Height) Wanted(FormControl control)
    {
        var area = Of(control);
        var font = FormFont.Of(control);
        var border = BorderOf(control);
        if (control.Edit is { } edit)
        {
            var lines = edit.Lines;
            var width = edit.IsMultiLine && control.WordWrap ? area.Width : lines.Max(l => font.Width(edit.Shown(l.Start, l.Length))) + 2 * border + TextMargin + TextEdge + (HasDropButton(control) ? Bar : 0);
            return (width, lines.Count * font.Height + 2 * border + 2 * TextTop);
        }
        var (extraX, extraY) = control.Kind switch
        {
            VbaControlKind.CommandButton or VbaControlKind.ToggleButton => (12, 8),
            VbaControlKind.CheckBox or VbaControlKind.OptionButton => (18, 4),
            _ => (2 * border, 2 * border),
        };
        var room = control.WordWrap ? Math.Max(1, area.Width - extraX) : int.MaxValue;
        var broken = font.Break(control.Caption, room);
        var text = broken.Max(l => font.Width(control.Caption.AsSpan(l.Start, l.Length)));
        return ((control.WordWrap ? room : text) + extraX, broken.Count * font.Height + extraY);
    }
}

/// <summary>How the tabs of a tab strip or a multipage lie.</summary>
static class FormTabsLayout
{
    /// <summary>What the rows of tabs take of the control, with the line between them and the page.</summary>
    internal static int HeadOf(FormControl control) => FormFont.Of(control).Height + 8;
}
