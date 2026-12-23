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
/// read off pictures of Excel's dialogs (tests/corpus/xlsx/questions/dialogs/looks.bas) and off the sizes it tells
/// (tests/corpus/xlsx/questions/vba/vbaforms/09-sizes.bas). A zoom enlarges what is drawn; the numbers here are those without it.
/// </summary>
static class FormSizes
{
    /// <summary>The width of a scroll bar and the length of its buttons.</summary>
    internal const int Bar = 17;

    internal static int PixelsOf(int measure) => Rounded(Exact(measure));

    static double Exact(int measure) => measure * 96 / 2540.0;

    static int Rounded(double pixels) => (int)Math.Floor(Math.Clamp(pixels, -1e8, 1e8) + 0.5);

    internal static int MeasureOf(double pixels) => (int)Math.Round(pixels * 2540 / 96, MidpointRounding.AwayFromZero);

    internal static double PointsOf(int pixels) => pixels * 0.75;

    // ---------------------------------------------------------------- places

    /// <summary>Where a control begins in the window of its dialog, and how much larger it is drawn: the zoom of all that holds it.</summary>
    internal static (double X, double Y, double Scale) Placed(FormControl control)
    {
        if (control.Holder is not { } holder)
            return (0, 0, 1);
        var (x, y, scale) = Placed(holder);
        if (control.Kind == VbaControlKind.Page)
        {
            var client = ClientOf(holder);
            return (x + client.X * scale, y + client.Y * scale, scale);
        }
        var (left, top) = OriginOf(holder);
        var view = holder.View!;
        var zoom = scale * view.Zoom / 100;
        // What is scrolled goes by whole pixels (measured: 20 points are 26 pixels, not 26.67).
        return (x + left * scale + (Exact(control.X) - Math.Floor(Exact(view.ScrollLeft))) * zoom, y + top * scale + (Exact(control.Y) - Math.Floor(Exact(view.ScrollTop))) * zoom, zoom);
    }

    /// <summary>The place of a control in the window of its dialog.</summary>
    internal static FormArea InWindow(FormControl control)
    {
        var (x, y, scale) = Placed(control);
        if (control.Kind == VbaControlKind.Page && control.Holder is { } owner)
        {
            var client = ClientOf(owner);
            return new(Rounded(x), Rounded(y), Rounded(client.Width * scale), Rounded(client.Height * scale));
        }
        var (left, top) = (Edge(control, x), Edge(control, y));
        return new(left, top, Math.Max(0, Edge(control, x + Exact(control.Width) * scale) - left), Math.Max(0, Edge(control, y + Exact(control.Height) * scale) - top));
    }

    /// <summary>
    /// The size of a control in its own pixels, those without a zoom. Its edges lie at whole pixels each, so that of two controls as wide one may have a pixel more
    /// (measured).
    /// </summary>
    internal static (int Width, int Height) SizeOf(FormControl control)
    {
        if (control.Kind == VbaControlKind.Page && control.Holder is { } owner)
        {
            var client = ClientOf(owner);
            return (client.Width, client.Height);
        }
        if (Placed(control) is { Scale: not 1 })
            return (PixelsOf(control.Width), PixelsOf(control.Height));
        var area = InWindow(control);
        return (area.Width, area.Height);
    }

    /// <summary>
    /// The pixel an edge of a control stands at: labels and pictures, which have no window of their own, reach to the next whole pixel, others are rounded (measured: a label at
    /// 118 points begins at pixel 158, one that ends at 112 points ends at 150; a check box at 46 points begins at 61).
    /// </summary>
    static int Edge(FormControl control, double pixels) => control.Kind is VbaControlKind.Label or VbaControlKind.Image ? (int)Math.Ceiling(Math.Clamp(pixels, -1e8, 1e8) - 0.02) : Rounded(pixels);

    /// <summary>A place in the window in the pixels of a control, as it would be without a zoom.</summary>
    internal static (int X, int Y) Own(FormControl control, int x, int y)
    {
        var (left, top, scale) = Placed(control);
        return scale == 1 ? (x - Edge(control, left), y - Edge(control, top)) : ((int)Math.Floor((x + 0.5 - left) / scale), (int)Math.Floor((y + 0.5 - top) / scale));
    }

    // ---------------------------------------------------------------- borders and insides

    /// <summary>The width of a control's border: two pixels for an effect, one for a line.</summary>
    internal static int BorderOf(FormControl control) => control.Kind switch
    {
        VbaControlKind.CheckBox or VbaControlKind.OptionButton or VbaControlKind.CommandButton or VbaControlKind.ToggleButton or VbaControlKind.Page
            or VbaControlKind.ScrollBar or VbaControlKind.SpinButton or VbaControlKind.TabStrip or VbaControlKind.MultiPage => 0,
        _ => control.SpecialEffect != 0 ? 2 : control.BorderStyle,
    };

    /// <summary>
    /// How far down the inside of a frame begins: its upper line runs through the middle of its caption, whatever that takes (measured: 7.5 pixels with a caption 13 high and an
    /// effect of two pixels).
    /// </summary>
    static double TopOf(FormControl holder) => BorderOf(holder) is var border && HasCaption(holder) ? (FormFont.Of(holder).Height + border) / 2.0 : border;

    internal static bool HasCaption(FormControl holder) => holder is { Kind: VbaControlKind.Frame, Caption.Length: > 0 };

    /// <summary>The first pixel of a frame's upper line.</summary>
    internal static int LineOf(FormControl holder) => HasCaption(holder) ? Rounded((FormFont.Of(holder).Height - BorderOf(holder)) / 2.0) : 0;

    /// <summary>Where the inside of a holder begins, in its own pixels.</summary>
    internal static (double X, double Y) OriginOf(FormControl holder)
    {
        var side = holder.View is { VerticalScrollBarSide: 1 } && BarsOf(holder).Down ? Bar : 0;
        return (BorderOf(holder) + side, TopOf(holder));
    }

    /// <summary>What a dialog, a frame or a page has inside, in its own pixels: without its border and the scroll bars it shows.</summary>
    internal static FormArea Inside(FormControl holder)
    {
        var (width, height) = SizeOf(holder);
        var (across, down) = BarsOf(holder);
        var (x, y) = OriginOf(holder);
        var (left, top, border) = ((int)x, Rounded(y), BorderOf(holder));
        return new(left, top, Math.Max(0, width - 2 * border - (down ? Bar : 0)), Math.Max(0, height - top - border - (across ? Bar : 0)));
    }

    /// <summary>The same in hundredths of a millimeter, as InsideWidth and InsideHeight tell it: half pixels of a frame's caption count.</summary>
    internal static (int Width, int Height) InsideMeasure(FormControl holder)
    {
        var (across, down) = BarsOf(holder);
        var bars = (Down: down ? MeasureOf(Bar) : 0, Across: across ? MeasureOf(Bar) : 0);
        if (holder is { Kind: VbaControlKind.Page, Holder: { } owner })
        {
            var client = ClientMeasure(owner);
            return (Math.Max(0, client.Width - bars.Down), Math.Max(0, client.Height - bars.Across));
        }
        // Each side of the border is rounded for itself (measured: a line all around takes 52 hundredths of a millimeter, not 53).
        var border = BorderOf(holder);
        return (Math.Max(0, holder.Width - 2 * MeasureOf(border) - bars.Down), Math.Max(0, holder.Height - 2 * MeasureOf(border) - MeasureOf(TopOf(holder) - border) - bars.Across));
    }

    /// <summary>The scroll bars a holder shows: those it has, always where KeepScrollBarsVisible says so, else as long as there is something to scroll.</summary>
    internal static (bool Across, bool Down) BarsOf(FormControl holder)
    {
        var view = holder.View!;
        if (view.ScrollBars == 0)
            return default;
        var (width, height) = holder.Kind == VbaControlKind.Page && holder.Holder is { } owner ? (ClientOf(owner) is var c ? (c.Width, c.Height) : default) : (PixelsOf(holder.Width), PixelsOf(holder.Height));
        var border = BorderOf(holder);
        var (across, down) = (PixelsOf(view.ScrollWidth) > width - 2 * border, PixelsOf(view.ScrollHeight) > height - border - TopOf(holder));
        return ((view.ScrollBars & 1) != 0 && ((view.KeepScrollBarsVisible & 1) != 0 || across), (view.ScrollBars & 2) != 0 && ((view.KeepScrollBarsVisible & 2) != 0 || down));
    }

    // ---------------------------------------------------------------- texts

    /// <summary>What lies between the border and a text: at the left with the margin to select lines in, and without it; and above.</summary>
    internal const int TextMargin = 8, TextEdge = 2, TextTop = 2;

    /// <summary>What lies beside a text in all: 12 pixels with the margin to select lines in, 4 without (measured by the widths of boxes that size themselves).</summary>
    static int BesideText(FormControl control) => control.Edit!.HasSelectionMargin ? TextMargin + 2 * TextEdge : 2 * TextEdge;

    /// <summary>The room of the text in a text box or a combo box, in the control's own pixels: it begins 9 pixels behind the border, without a SelectionMargin one (measured).</summary>
    internal static FormArea TextOf(FormControl control)
    {
        var (width, height) = SizeOf(control);
        var border = BorderOf(control);
        var margin = control.Edit!.HasSelectionMargin ? TextMargin + 1 : 1;
        var right = HasDropButton(control) ? Bar : 0;
        var (across, down) = TextBarsOf(control);
        return new(border + margin, border + TextTop, Math.Max(1, width - 2 * border - BesideText(control) - right - (down ? Bar : 0)), Math.Max(1, height - 2 * border - 2 * TextTop - (across ? Bar : 0)));
    }

    /// <summary>The scroll bars of a text box: it shows them only while it has the focus (measured), and only where it has something to scroll.</summary>
    internal static (bool Across, bool Down) TextBarsOf(FormControl control)
    {
        if (control.Edit is not { ScrollBars: not 0 } edit || control.Rows != null || !control.HasFocus)
            return default;
        return ((edit.ScrollBars & 1) != 0 && (!edit.IsMultiLine || !control.WordWrap), (edit.ScrollBars & 2) != 0 && edit.IsMultiLine);
    }

    internal static bool HasDropButton(FormControl control) => control.Edit is { } edit && control.Kind is VbaControlKind.ComboBox or VbaControlKind.RefEdit or VbaControlKind.TextBox
        && (edit.ShowDropButtonWhen == 2 || edit.ShowDropButtonWhen == 1 && control.HasFocus);

    /// <summary>The button of a combo box, in its own pixels.</summary>
    internal static FormArea DropOf(FormControl control)
    {
        var (width, height) = SizeOf(control);
        var border = BorderOf(control);
        return new(width - border - Bar, border, Bar, Math.Max(0, height - 2 * border));
    }

    // ---------------------------------------------------------------- lists

    /// <summary>The height of a row: that of the font, more with the signs of the option style (measured: 13 and 17 pixels).</summary>
    internal static int RowOf(FormControl control) => FormFont.Of(control).Height is var height && control.Rows!.ListStyle == 1 ? Math.Max(height, 13) + 4 : height;

    /// <summary>What the signs of the option style take at the left (measured: 17 pixels).</summary>
    internal static int SignsOf(FormControl control) => control.Rows!.ListStyle == 1 ? 17 : 0;

    internal static int RowsSeen(FormControl control) => control.Rows is { } rows && control.Edit != null
        ? Math.Max(1, Math.Min(rows.ListRows, rows.Items.Count))
        : Math.Max(1, ListOf(control).Height / Math.Max(1, RowOf(control)));

    /// <summary>The room of a list box's rows, in its own pixels: inside of the border, below the headings, without the scroll bars; that of a dropped list in the list's.</summary>
    internal static FormArea ListOf(FormControl control)
    {
        if (control.Edit != null)
        {
            var (list, bar) = DroppedOf(control);
            var top = 1 + HeadsOf(control);
            return new(1, top, Math.Max(0, list.Width - 2 - (bar ? Bar : 0)), Math.Max(0, list.Height - 1 - top));
        }
        var (width, height) = SizeOf(control);
        var border = BorderOf(control);
        var (across, down) = ListBarsOf(control);
        var head = HeadsOf(control);
        return new(border, border + head, Math.Max(0, width - 2 * border - (down ? Bar : 0)), Math.Max(0, height - 2 * border - head - (across ? Bar : 0)));
    }

    /// <summary>The headings take a row of their own, the last line of it a rule (measured).</summary>
    internal static int HeadsOf(FormControl control) => control.Rows!.HasHeads ? FormFont.Of(control).Height : 0;

    internal static (bool Across, bool Down) ListBarsOf(FormControl control)
    {
        var (width, height) = SizeOf(control);
        var border = BorderOf(control);
        (width, height) = (width - 2 * border, height - 2 * border - HeadsOf(control));
        var row = Math.Max(1, RowOf(control));
        var count = control.Rows!.Items.Count;
        if (count == 0)
            return default;
        var down = count > Math.Max(1, height / row);
        var across = WidthOfRows(control) > width - (down ? Bar : 0);
        if (across && !down)
            down = count > Math.Max(1, (height - Bar) / row);
        return (across, down);
    }

    /// <summary>The least width a column without one takes: 72 points (measured: a list 66 points wide gets a scroll bar for its one column).</summary>
    const int LeastColumn = 96;

    /// <summary>What columns behind the first have before their text beyond that of the first.</summary>
    internal const int ColumnGap = 2;

    /// <summary>The widths of the columns of a list in pixels: those given, the others share what is left.</summary>
    internal static int[] ColumnsOf(FormControl control)
    {
        var rows = control.Rows!;
        int room;
        if (control.Edit != null)
        {
            var (list, bar) = DroppedOf(control);
            room = list.Width - 2 - (bar ? Bar : 0) - SignsOf(control);
        }
        else
            room = SizeOf(control).Width - 2 * BorderOf(control) - SignsOf(control);
        var count = rows.ColumnCount < 0 ? rows.Width : Math.Max(1, rows.ColumnCount);
        var widths = new int[Math.Min(count, 1000)];
        var (left, open) = (room, 0);
        for (var i = 0; i < widths.Length; i++)
        {
            widths[i] = i < rows.Widths.Length && rows.Widths[i] >= 0 ? PixelsOf(rows.Widths[i]) : -1;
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

    internal static int WidthOfRows(FormControl control) => ColumnsOf(control).Sum() + SignsOf(control);

    /// <summary>
    /// The list a combo box drops: two pixels wider than the box, or than ListWidth says, with a line around it, right below the box; and whether it has a scroll bar
    /// (measured: a box of 96 pixels has a list of 98, one with a ListWidth of 160 pixels one of 162).
    /// </summary>
    internal static ((int Width, int Height) Size, bool HasBar) DroppedOf(FormControl control)
    {
        var rows = control.Rows!;
        var width = rows.ListWidth > 0 ? PixelsOf(rows.ListWidth) : SizeOf(control).Width;
        var seen = RowsSeen(control);
        return ((Math.Max(width, 20) + 2, seen * RowOf(control) + HeadsOf(control) + 2), rows.Items.Count > seen);
    }

    /// <summary>The place of the dropped list in the window.</summary>
    internal static FormArea ListInWindow(FormControl control)
    {
        var box = InWindow(control);
        var scale = Placed(control).Scale;
        var ((width, height), _) = DroppedOf(control);
        return new(box.X, box.Bottom, Rounded(width * scale), Rounded(height * scale));
    }

    // ---------------------------------------------------------------- tabs

    /// <summary>The place of the page or of what stands in the place of one, in the control's own pixels: within a border of two pixels on all sides.</summary>
    internal static FormArea ClientOf(FormControl control)
    {
        var (width, height) = SizeOf(control);
        var head = control.Tabs!.Style == 2 ? 2 : FormTabsLayout.HeadOf(control) + 2;
        return control.Tabs.Orientation switch
        {
            1 => new(2, 2, Math.Max(0, width - 4), Math.Max(0, height - head - 2)),
            2 => new(head, 2, Math.Max(0, width - head - 2), Math.Max(0, height - 4)),
            3 => new(2, 2, Math.Max(0, width - head - 2), Math.Max(0, height - 4)),
            _ => new(2, head, Math.Max(0, width - 4), Math.Max(0, height - head - 2)),
        };
    }

    /// <summary>The same in hundredths of a millimeter, as programs are told it: the control's own size less the border on both sides and the tabs.</summary>
    internal static (int X, int Y, int Width, int Height) ClientMeasure(FormControl control)
    {
        var edge = MeasureOf(2);
        var head = control.Tabs!.Style == 2 ? edge : MeasureOf(FormTabsLayout.HeadOf(control)) + edge;
        var (across, down) = (Math.Max(0, control.Width - edge), Math.Max(0, control.Height - edge));
        return control.Tabs.Orientation switch
        {
            1 => (edge, edge, Math.Max(0, across - edge), Math.Max(0, down - head)),
            2 => (head, edge, Math.Max(0, across - head), Math.Max(0, down - edge)),
            3 => (edge, edge, Math.Max(0, across - head), Math.Max(0, down - edge)),
            _ => (edge, head, Math.Max(0, across - edge), Math.Max(0, down - head)),
        };
    }

    // ---------------------------------------------------------------- sizes that follow

    /// <summary>
    /// The size that follows from what a control shows, when that changes: of one that sizes itself (AutoSize), and the height of a list box of whole lines
    /// (IntegralHeight). Both go by the size the control took last, not by one a program gave it before the dialog was shown (measured: a list set from 100 to 60 points
    /// high in Initialize gets the height of the rows that fit in 100 with the next font).
    /// </summary>
    internal static void Fit(FormControl control)
    {
        if (control.AutoSize && !(control.Rows != null && control.Edit == null))
        {
            var (width, height) = Wanted(control);
            // The next lines are broken in the width this gives, not in one a program set meanwhile (measured: a label that has shrunk to a short word breaks a long text into its letters).
            (control.OwnWidth, control.OwnHeight) = (MeasureOf(width), MeasureOf(height));
            (control.Width, control.Height) = (control.OwnWidth, control.OwnHeight);
        }
        else if (control.Rows is { IsIntegral: true } && control.Edit == null)
        {
            var (border, row) = (BorderOf(control), Math.Max(1, RowOf(control)));
            var rows = Math.Max(1, (PixelsOf(control.OwnHeight) - 2 * border) / row);
            // The border counts for a little more than its pixels: measured, 6 rows of 13 pixels in a line are told as 60.15 points, 7 in a sunken edge as 71.45.
            control.OwnHeight = MeasureOf(rows * row) + (border == 0 ? 0 : border == 1 ? 58 : 113);
            (control.Width, control.Height, control.IsFitted) = (control.OwnWidth, control.OwnHeight, true);
            if (ListBarsOf(control).Across)
                control.Height += MeasureOf(Bar);
            control.FittedSize = (control.Width, control.Height);
        }
        else if (control.IsFitted)
            (control.Width, control.Height, control.IsFitted) = (control.OwnWidth, control.OwnHeight, false);
    }

    /// <summary>
    /// The size a control that sizes itself wants. Measured with "Tahoma" of 8.25 points, whose lines are 13 pixels high: a label takes its text and a pixel, one without a
    /// text 15 by 15 pixels; a button 17 pixels more than its text and 16 in height, a check box 27 and 10, a text box 16 and 8. Where a text is broken into lines, the longest
    /// says how wide it is.
    /// </summary>
    static (int Width, int Height) Wanted(FormControl control)
    {
        var font = FormFont.Of(control);
        var border = BorderOf(control);
        var own = PixelsOf(control.OwnWidth);
        if (control.Edit is { } edit)
        {
            var lines = edit.Lines;
            var (more, text) = (BesideText(control) + 2 * border + (HasDropButton(control) ? Bar : 0), 0);
            foreach (var line in lines)
                text = Math.Max(text, font.Width(edit.Shown(line.Start, line.Length)));
            return (text + more, lines.Count * font.Height + 2 * border + 2 * TextTop);
        }
        var (extraX, extraY, taken) = control.Kind switch
        {
            VbaControlKind.CommandButton or VbaControlKind.ToggleButton => (17, 16, 12),
            VbaControlKind.CheckBox or VbaControlKind.OptionButton => (27, 10, 18),
            _ => (2 * border + 1, 2 * border, 2 * border),
        };
        if (control.Kind == VbaControlKind.Label && control.Caption.Length == 0)
            return (font.Height + 2 + 2 * border, font.Height + 2 + 2 * border);
        var broken = font.Break(control.Caption, control.WordWrap ? Math.Max(1, own - taken) : int.MaxValue);
        var widest = 0;
        for (var i = 0; i < broken.Count; i++)
        {
            // Blanks where a line was broken do not count, others at its end do (measured).
            var line = control.Caption.AsSpan(broken[i].Start, broken[i].Length);
            widest = Math.Max(widest, font.Width(i + 1 < broken.Count && broken[i + 1].Start == broken[i].Start + broken[i].Length ? line.TrimEnd(' ') : line));
        }
        return (widest + extraX, broken.Count * font.Height + extraY);
    }
}
