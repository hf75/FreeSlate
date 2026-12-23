using System.Globalization;
using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Slicers;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

using CellBorder = Styles.CellBorder;
using DrawingGradient = Drawing.GradientFill;
using DrawingStop = Drawing.GradientStop;

/// <summary>
/// Slicers and timelines over the cells, as Excel 16 draws them in its window and prints them (where their parts lie:
/// SlicerLayout and TimelineLayout; measured in pictures of its window at 75, 100, 130 and 200 percent and on its pages):
/// <list type="bullet">
/// <item>Each part has the format its style gives it over that of the whole, side by side also for the lines around it.
/// The header has none but its own line below it.</item>
/// <item>The buttons of a slicer have their corners cut by two pixels on the screen, as large as they may be; thicker lines
/// go around them as a square pen does. On paper their corners are square.</item>
/// <item>Texts stand in the middle of their button, 9 pixels from its left side. What does not fit is cut after a character
/// and ends with three dots, of which there are fewer where not even they fit; what is higher than its button is cut there.</item>
/// <item>A slicer's texts have the font of the workbook's style Normal, on paper also another one its style names;
/// a timeline's are in Aptos Narrow in every workbook.</item>
/// <item>The buttons of the header and the arrows of the scroll bar are not printed. Excel prints the texts and lines of a
/// slicer in the size they have at the zoom of its window, whatever the page is scaled to: here they are scaled with the
/// page, as timelines are there too.</item>
/// </list>
/// </summary>
abstract partial class SheetPainter
{
    /// <summary>
    /// Draws the slicer or the timeline an object stands for among its items; false for other objects and for one whose
    /// parts are missing or damaged: its shape says that for programs that know none.
    /// </summary>
    protected bool Panel(SheetDrawings.Anchor anchor, double left, double top, double right, double bottom, List<SceneItem> drawn)
    {
        if (device.Drawings?.Panels is not { } panels || !panels.Has(anchor.Index) || right - left < 1 || bottom - top < 1)
            return false;
        var had = items;
        items = [];
        try
        {
            var pointer = panels.View is { } view && view.Pointer.Index == anchor.Index ? (view.Pointer.X, view.Pointer.Y) : ((double X, double Y)?)null;
            if (panels.Slicer(anchor.Index) is { } slicer)
                SlicerPanel(slicer, SlicerFormats.Layout(device, styles, slicer, left, top, right, bottom, Stretch(anchor, bottom - top), panels.View), panels.View, pointer);
            else if (panels.Timeline(anchor.Index) is { } timeline)
                TimelinePanel(timeline, SlicerFormats.Layout(device, styles, timeline, left, top, right, bottom, panels.View), pointer != null);
            else
                return false;
            drawn.AddRange(items);
            return true;
        }
        catch (Exception e) when (e is InvalidDataException or FormatException or System.Xml.XmlException or InvalidOperationException)
        {
            return false;
        }
        finally
        {
            items = had;
        }
    }

    /// <summary>How much higher than on the screen the cells under an object are printed, beside what the page is scaled by.</summary>
    double Stretch(SheetDrawings.Anchor anchor, double height)
    {
        if (!device.OnPaper || anchor.Sized)
            return 1;
        var screen = SheetDrawings.Pixels(anchor.ToRowOffset) - SheetDrawings.Pixels(anchor.RowOffset);
        for (var row = anchor.Row; row < anchor.ToRow; row++)
            screen += device.ScreenHeight(row);
        return screen > 0 ? height / (screen * 0.75 / device.Point * device.Percent / 100) : 1;
    }

    CellFormat PartOf(SlicerStyle style, SlicerStylePart part, SlicerStylePart? over = null) => SlicerFormats.Of(styles, style, part, device.OnPaper, over);

    // ---------------------------------------------------------------- slicers

    static readonly RgbColor BarGround = Rgb(0xF0F0F0), BarThumb = Rgb(0x858585), BarThumbEnd = Rgb(0x929292), White = new(1, 1, 1);

    void SlicerPanel(Slicer slicer, SlicerLayout layout, SlicerView? view, (double X, double Y)? pointer)
    {
        var style = SlicerFormats.StyleOf(slicer, styles);
        var (whole, header) = (PartOf(style, SlicerStylePart.Whole), PartOf(style, SlicerStylePart.Header));
        Rect(layout.Left, layout.Top, layout.Right - layout.Left, layout.Bottom - layout.Top, Ground);
        Filled(whole.Fill, layout.Left, layout.Top, layout.Right, layout.Bottom, cut: false);
        // A header whose own format has another line than the one below it is boxed on all sides, over the frame.
        var boxed = layout.HasHeader && style[SlicerStylePart.Header]?.Border is { } lines && (lines.Left.Style != BorderStyle.None || lines.Right.Style != BorderStyle.None || lines.Top.Style != BorderStyle.None);
        if (layout.HasHeader)
        {
            // The header's own fill reaches from side to side, its line, or that of the whole, only over the items.
            if (style[SlicerStylePart.Header]?.Fill != null)
                Filled(header.Fill, layout.Left, layout.Top, layout.Right, layout.HeaderEnd, cut: false);
            var line = EdgeOf(header.Border.Bottom);
            if (!boxed)
                Side(line, true, layout.HeaderEnd - Math.Max(line.Width, 1), layout.ItemsLeft, layout.BarRight);
            var (roomTop, roomBottom) = layout.CaptionRoom(Math.Max(line.Width, 1));
            var from = layout.TextLeft;
            Label(slicer.Caption, header.Font, from, layout.CaptionRight, roomTop, roomBottom, items);
            if (!device.OnPaper)
            {
                SeveralSign(layout.Several, view?.Several.Contains(slicer.Name) == true);
                ClearSign(layout.Clear, slicer.Cache.IsFiltered);
            }
        }

        var shown = slicer.Items;
        var (first, end) = layout.InSight;
        var hovered = pointer is { } at ? layout.ItemAt(at.X, at.Y) : -1;
        var had = items;
        items = [];
        var formats = new CellFormat?[4];
        for (var i = first; i < end; i++)
        {
            if (layout.Item(i) is not { } box)
                break;
            if (box.Top >= layout.ItemsBottom)
                break;
            var item = shown[i];
            var state = (item.Chosen ? 2 : 0) + (item.HasData ? 0 : 1);
            var part = (SlicerStylePart)((int)SlicerStylePart.UnselectedItemWithData + state);
            var format = i == hovered ? PartOf(style, part, (SlicerStylePart)((int)SlicerStylePart.HoveredUnselectedItemWithData + state)) : formats[state] ??= PartOf(style, part);
            Filled(format.Fill, box.Left, box.Top, box.Right, box.Bottom, cut: !device.OnPaper);
            Frame(format.Border, box.Left, box.Top, box.Right, box.Bottom, cut: !device.OnPaper);
            var inset = 9 * layout.Unit;
            var text = new List<SceneItem>();
            Label(item.Caption, format.Font, box.Left + inset, box.Right - inset, box.Top, box.Bottom, text);
            var (ascent, descent, _) = Vertical(format.Font);
            if (ascent + descent > box.Bottom - box.Top)
                Cut(box.Left, box.Top, box.Right, box.Bottom, text);
            else
                items.AddRange(text);
        }
        var buttons = items;
        items = had;
        Cut(layout.ItemsLeft, layout.ItemsTop, layout.ItemsRight, layout.ItemsBottom, buttons);

        if (layout.HasBar)
        {
            var line = device.OnPaper ? layout.Unit : 1;
            Rect(layout.BarLeft - line, layout.ItemsTop, line, layout.ItemsBottom - layout.ItemsTop, White);
            Rect(layout.BarLeft, layout.ItemsTop, layout.BarRight - layout.BarLeft, layout.ItemsBottom - layout.ItemsTop, BarGround);
            if (layout.Thumb is { } thumb)
            {
                Rect(thumb.Left, thumb.Top, thumb.Right - thumb.Left, thumb.Bottom - thumb.Top, BarThumb);
                Rect(thumb.Left, thumb.Top, thumb.Right - thumb.Left, line, BarThumbEnd);
                Rect(thumb.Left, thumb.Bottom - line, thumb.Right - thumb.Left, line, BarThumbEnd);
            }
        }
        Frame(whole.Border, layout.Left, layout.Top, layout.Right, layout.Bottom, cut: false);
        if (boxed)
            Frame(header.Border, layout.Left, layout.Top, layout.Right, layout.HeaderEnd, cut: false);
    }

    /// <summary>What lies in a box, cut there.</summary>
    void Cut(double x0, double y0, double x1, double y1, List<SceneItem> drawn)
    {
        if (drawn.Count > 0 && x1 > x0 && y1 > y0)
            items.Add(new ClipItem(x0 * Pt, y0 * Pt, (x1 - x0) * Pt, (y1 - y0) * Pt, drawn));
    }

    /// <summary>Fills a box, a button's (cut) without the two pixels and the one at its corners.</summary>
    void Filled(CellFill fill, double x0, double y0, double x1, double y1, bool cut)
    {
        if (fill.Gradient == null && fill.Pattern == FillPattern.None || x1 <= x0 || y1 <= y0)
            return;
        var had = items;
        items = [];
        Fill(fill, x0, fill.Gradient != null ? y0 + GradientRise : y0, x1 - 1, y1 - 1);
        var (whole, definitions) = (items.Where(i => i is not DefsItem).ToList(), items.Where(i => i is DefsItem));
        items = had;
        items.AddRange(definitions);
        if (!cut || x1 - x0 < 5 || y1 - y0 < 5)
        {
            items.AddRange(whole);
            return;
        }
        foreach (var (inset, from, to) in new[] { (2, y0, y0 + 1), (1, y0 + 1, y0 + 2), (0, y0 + 2, y1 - 2), (1, y1 - 2, y1 - 1), (2, y1 - 1, y1) })
        {
            if (whole is [RectItem { } plain])
                Rect(x0 + inset, from, x1 - x0 - 2 * inset, to - from, plain.Color);
            else
                Cut(x0 + inset, from, x1 - inset, to, whole);
        }
    }

    /// <summary>The lines within the sides of a box; around a button (cut) they go as a square pen of their width does over its corners.</summary>
    void Frame(CellBorder border, double x0, double y0, double x1, double y1, bool cut)
    {
        var (left, right, top, bottom) = (EdgeOf(border.Left), EdgeOf(border.Right), EdgeOf(border.Top), EdgeOf(border.Bottom));
        cut &= x1 - x0 >= 5 && y1 - y0 >= 5;
        var inset = cut ? 2 : 0;
        Side(top, true, y0, x0 + inset, x1 - inset);
        Side(bottom, true, y1 - bottom.Width, x0 + inset, x1 - inset);
        Side(left, false, x0, y0 + inset, y1 - inset);
        Side(right, false, x1 - right.Width, y0 + inset, y1 - inset);
        if (!cut)
            return;
        Corner(top, left, x0 + 1, y0 + 1, 0, 0);
        Corner(top, right, x1 - 1, y0 + 1, 1, 0);
        Corner(bottom, left, x0 + 1, y1 - 1, 0, 1);
        Corner(bottom, right, x1 - 1, y1 - 1, 1, 1);

        void Corner(Edge across, Edge down, double x, double y, int before, int above)
        {
            var edge = across.IsNone ? down : across;
            if (!edge.IsNone)
                Rect(x - before * edge.Width, y - above * edge.Width, edge.Width, edge.Width, edge.Color);
        }
    }

    /// <summary>A line of a box, its first pixels across it from <paramref name="across"/> on; a double one leaves its middle free.</summary>
    void Side(Edge edge, bool horizontal, double across, double from, double to)
    {
        if (edge.IsNone || to <= from)
            return;
        if (!edge.IsDouble)
        {
            Stroke(edge, horizontal, across, from, to, items);
            return;
        }
        foreach (var at in new[] { across, across + edge.Width - Thin })
        {
            if (horizontal)
                Line(from, at, to - from, Thin, edge.Color, items);
            else
                Line(at, from, Thin, to - from, edge.Color, items);
        }
    }

    /// <summary>A text from a place on, in the middle between an upper and a lower one, cut to the room up to another place.</summary>
    void Label(string text, CellFont font, double from, double to, double top, double bottom, List<SceneItem> drawn)
    {
        text = Lined(text);
        if (text.Length == 0)
            return;
        var laid = Lay(new RichTextRun(text, font));
        var fitted = Fitted(text, laid, to - from);
        var (ascent, descent, _) = Vertical(font);
        if (fitted.Length > 0)
            Draw(laid, fitted, from, top + Math.Truncate((bottom - top - ascent - descent) / 2) + ascent, null, drawn);
    }

    /// <summary>A text on one line: breaks and tabs in it are left out, nothing stands for them ("Two", "lines" come as "Twolines").</summary>
    static string Lined(string text) => text.Any(char.IsControl) ? string.Concat(text.Where(c => !char.IsControl(c))) : text;

    /// <summary>As much of a text as has room, with three dots where it is cut: after any character, also a blank; as many of the dots as fit where nothing else does.</summary>
    static string Fitted(string text, Laid laid, double room)
    {
        if (laid.Advance <= room)
            return text;
        const string Dots = "...";
        var left = room - laid.Widths.Width(Dots);
        if (left < 0)
        {
            for (var dots = 2; dots > 0; dots--)
            {
                if (laid.Widths.Width(Dots[..dots]) <= room)
                    return Dots[..dots];
            }
            return "";
        }
        var end = 0;
        while (end < text.Length)
        {
            var next = end + (char.IsHighSurrogate(text[end]) && end + 1 < text.Length ? 2 : 1);
            left -= laid.Widths.Width(text[end..next]);
            if (left < 0)
                break;
            end = next;
        }
        return text[..end] + Dots;
    }

    // ---------------------------------------------------------------- the signs of the header

    /// <summary>The path of a line through points of a sign's own square, which begins at a pixel of the device and is so many times as large.</summary>
    string Path(double x, double y, double scale, bool closed, params ReadOnlySpan<(double X, double Y)> points)
    {
        var path = new StringBuilder();
        foreach (var (px, py) in points)
        {
            path.Append(path.Length == 0 ? "M" : " L").Append(' ').Append(((x + px * scale) * Pt).ToString("0.####", CultureInfo.InvariantCulture))
                .Append(' ').Append(((y + py * scale) * Pt).ToString("0.####", CultureInfo.InvariantCulture));
        }
        return closed ? path.Append(" Z").ToString() : path.ToString();
    }

    /// <summary>The sign of the button that lets clicks choose several items: a list with a check mark before each of its three lines; on a yellow ground while it is pressed.</summary>
    void SeveralSign((double Left, double Top, double Size) at, bool pressed)
    {
        var (x, y, scale) = (at.Left, at.Top, at.Size / 16);
        var paths = new List<PathItem>();
        if (pressed)
        {
            var (left, top, wide, high) = (Math.Round(x - 3 * scale), Math.Round(y - 4 * scale), Math.Round(22 * scale), Math.Round(23 * scale));
            Shape(new DrawingGradient([new DrawingStop(0, Rgb(0xFBECA1)), new DrawingStop(0.2, Rgb(0xFAE98D)), new DrawingStop(1, Rgb(0xFDF8F1))], 90, true, null, (0, 0, 0, 0), (0, 0, 0, 0), true), left, top, wide, high);
            paths.Add(new PathItem(Path(left, top, 1, true, (1, 0.5), (wide - 1, 0.5), (wide - 0.5, 1), (wide - 0.5, high - 1), (wide - 1, high - 0.5), (1, high - 0.5), (0.5, high - 1), (0.5, 1)), null, Rgb(0x999999), Pt));
        }
        var ink = Rgb(0x3A3A38);
        for (var row = 0; row < 15; row += 5)
        {
            paths.Add(new PathItem(Path(x, y, scale, false, (0.2, row + 2.2), (2.5, row + 4.5), (6.8, row + 0.2)), null, ink, 1.35 * scale * Pt));
            paths.Add(new PathItem(Path(x, y, scale, false, (8, row + 3.5), (16, row + 3.5)), null, ink, scale * Pt));
        }
        items.Add(new PathsItem(paths));
    }

    /// <summary>The sign of the button that clears a slicer's filter: a funnel with a red cross; pale where nothing is filtered.</summary>
    void ClearSign((double Left, double Top, double Size) at, bool filtered)
    {
        var (x, y, scale) = (at.Left, at.Top, at.Size / 16);
        var (line, inside, cross) = filtered ? (Rgb(0x3A3A38), Rgb(0xFAFAFA), Rgb(0xEF504E)) : (Rgb(0x999999), Rgb(0xF1F1F1), Rgb(0xBBBBBB));
        items.Add(new PathsItem(
        [
            new PathItem(Path(x, y, scale, true, (0.5, 0.5), (15.5, 0.5), (15.5, 3.2), (9.8, 8.7), (6.5, 12), (6.5, 8.9), (0.5, 3.2)), inside, null, 0),
            new PathItem(Path(x, y, scale, true, (0, 0), (16, 0), (16, 3), (15, 3), (15, 1), (1, 1), (1, 3), (0, 3)), line, null, 0),
            new PathItem(Path(x, y, scale, false, (0.4, 3.1), (6.3, 8.7)), null, line, 1.3 * scale * Pt),
            new PathItem(Path(x, y, scale, false, (15.6, 3.1), (10.2, 8.2)), null, line, 1.3 * scale * Pt),
            new PathItem(Path(x, y, scale, true, (6, 8.6), (7, 8.6), (7, 15), (6, 15)), line, null, 0),
            new PathItem(Path(x, y, scale, false, (9.1, 9.1), (15.9, 15.9)), null, cross, 1.35 * scale * Pt),
            new PathItem(Path(x, y, scale, false, (15.9, 9.1), (9.1, 15.9)), null, cross, 1.35 * scale * Pt),
        ]));
    }

    // ---------------------------------------------------------------- timelines

    static readonly RgbColor LevelSign = Rgb(0xB2B2B2), BoxLine = Rgb(0xC4C4C4), BoxArrow = Rgb(0x777777);

    void TimelinePanel(Timeline timeline, TimelineLayout layout, bool handles)
    {
        var cache = timeline.Cache;
        var (style, words) = (SlicerFormats.StyleOf(timeline, styles), TimelineWords.For(sheet.Workbook.Culture));
        var (whole, header) = (TimePart(style, SlicerStylePart.Whole), TimePart(style, SlicerStylePart.Header));
        var frame = Framed(whole.Border) ? whole.Border : new CellBorder();
        var line = device.OnPaper ? layout.Unit : 1;
        // The lines on paper stand in the middle of their places.
        var half = device.OnPaper ? line / 2 : 0;
        var (x0, y0, x1, y1) = (layout.Left - half, layout.Top - half, layout.Right - half + line, layout.Bottom - half + line);
        Rect(x0, y0, x1 - x0, y1 - y0, Ground);
        Painted(whole.Fill, x0, y0, x1, y1);
        var had = items;
        items = [];

        if (timeline.ShowHeader)
        {
            if (style[SlicerStylePart.Header]?.Fill != null)
                Painted(header.Fill, x0, y0, x1, layout.HeaderLine - half + 2 * line);
            Wide(Trimmed(Lined(timeline.Caption), header.Font, layout.CaptionRight - layout.ContentLeft), header.Font, layout.ContentLeft, layout.CaptionBaseline);
            // The line is the frame's: one of the header's own does not show.
            Side(EdgeOf(frame.Bottom), true, layout.HeaderLine - half, layout.ContentLeft - (device.OnPaper ? 0 : 1), layout.ContentRight);
            if (!device.OnPaper)
                ClearFunnel(layout.Clear, cache.IsFiltered);
        }
        var (level, levelFont) = (words.Levels[(int)layout.Level], TimePart(style, SlicerStylePart.TimeLevel).Font);
        var levelStart = layout.LevelEnd - WidthOf(level, levelFont);
        if (timeline.ShowSelectionLabel)
        {
            var font = TimePart(style, SlicerStylePart.SelectionLabel).Font;
            Wide(Trimmed(cache.PeriodName(words, timeline.SelectionLevel), font, (timeline.ShowTimeLevel ? levelStart - 4 * layout.Unit : layout.ContentRight) - layout.ContentLeft), font, layout.ContentLeft, layout.LabelBaseline);
        }
        if (timeline.ShowTimeLevel)
        {
            Wide(level, levelFont, levelStart, layout.LevelBaseline);
            var (left, right, top, bottom) = layout.LevelSign;
            items.Add(new PathsItem([new PathItem(Path(0, 0, 1, true, (left, top), (right, top), ((left + right) / 2, bottom)), LevelSign, null, 0)]));
        }
        Tiles(cache, style, layout, words);
        if (handles && cache.Period is { } period && !device.OnPaper)
            Handles(period, layout);
        TimeBar(cache, style, layout, line, half);

        var drawn = items;
        items = had;
        Cut(x0, y0, x1, y1, drawn);
        Frame(frame, x0, y0, x1, y1, cut: false);
    }

    /// <summary>
    /// Whether a timeline shows the lines of its whole: only where all four are alike, thin and solid ones, does it have a
    /// frame and the line below its header (measured: medium, thick, dashed, dotted, double and hair lines, lines on three
    /// sides, one of another color, four different ones: neither).
    /// </summary>
    static bool Framed(CellBorder border) => border.Bottom.Style == BorderStyle.Thin && border.Top == border.Bottom && border.Left == border.Bottom && border.Right == border.Bottom;

    CellFormat TimePart(SlicerStyle style, SlicerStylePart part) => SlicerFormats.Of(styles, style, part);

    /// <summary>
    /// The first day drawn as chosen and the one after the last, counted from the layout's first: all where nothing is
    /// filtered; null where a filter asks for something else than a period.
    /// </summary>
    static (double From, double To)? Shown(TimelineCache cache, TimelineLayout layout) =>
        !cache.IsFiltered ? (0, layout.Days) : cache.Period is var (first, last) ? ((first - layout.First).TotalDays, (last - layout.First).TotalDays + 1) : null;

    /// <summary>A fill of a timeline's part: patterns do not show there.</summary>
    void Painted(CellFill fill, double x0, double y0, double x1, double y1)
    {
        if (fill.Gradient != null || fill.Pattern == FillPattern.Solid)
            Filled(fill, x0, y0, x1, y1, cut: false);
    }

    void Tiles(TimelineCache cache, SlicerStyle style, TimelineLayout layout, TimelineWords words)
    {
        var (upper, lower) = (TimePart(style, SlicerStylePart.PeriodLabel1).Font, TimePart(style, SlicerStylePart.PeriodLabel2).Font);
        var tiles = layout.Tiles().Select(t => (t.Start, From: (t.Start - layout.First).TotalDays, To: (t.End - layout.First).TotalDays, Label: words.Tile(t.Start, layout.Level))).ToList();
        var had = items;
        items = [];
        var others = TimeTile(style, SlicerStylePart.UnselectedTimeBlock);
        foreach (var tile in tiles)
            Tile(others, layout.At(tile.From), layout.At(tile.To) - layout.Gap);

        // The chosen part: a band in the color of its gaps, over it its tiles, of the first and the last as much as is chosen.
        if (Shown(cache, layout) is var (from, to))
        {
            (from, to) = (Math.Max(from, 0), Math.Min(to, layout.Days));
            if (to > from)
                Tile(TimeTile(style, SlicerStylePart.SelectedTimeBlockSpace), layout.At(from), layout.At(to));
            var chosen = TimeTile(style, SlicerStylePart.SelectedTimeBlock);
            foreach (var tile in tiles.Where(t => t.To > from && t.From < to))
                Tile(chosen, layout.At(Math.Max(tile.From, from)), tile.To <= to ? layout.At(tile.To) - layout.Gap : layout.At(to));
        }

        // The labels begin a pixel after their tile's side and end two before that of the next one; that of the years, or
        // whatever the tiles belong to, stands over the first of it that is in sight as a whole.
        string? group = null;
        for (var i = 0; i < tiles.Count; i++)
        {
            var (tile, left) = (tiles[i], layout.At(tiles[i].From));
            Label(tile.Label.Own, lower, layout.LowerBaseline, layout.At(tile.To));
            if (left >= layout.TilesLeft && tile.Label.Above != group)
            {
                group = tile.Label.Above;
                var next = i + 1;
                while (next < tiles.Count && tiles[next].Label.Above == group)
                    next++;
                Label(group, upper, layout.UpperBaseline, next < tiles.Count ? layout.At(tiles[next].From) : double.PositiveInfinity);
            }

            void Label(string text, CellFont font, double baseline, double end)
            {
                var own = items;
                items = [];
                Wide(Trimmed(text, font, end - left - 3 * layout.Unit), font, left + layout.Unit, baseline);
                var label = items;
                items = own;
                Cut(left, baseline - 2 * SizeOf(font), Math.Min(end, layout.TilesRight - 2 * layout.Unit), baseline + SizeOf(font), label);
            }
        }
        var drawn = items;
        items = had;
        Cut(layout.TilesLeft, layout.Top, layout.TilesRight, layout.TilesBottom, drawn);

        void Tile((CellFill Fill, CellBorder Border) format, double left, double right)
        {
            Blended(format.Fill, left, layout.TilesTop, right, layout.TilesBottom);
            if (right - left >= 1)
                Frame(format.Border, left, layout.TilesTop, right, layout.TilesBottom, cut: false);
        }
    }

    /// <summary>The fill and the lines of a tile: its own only, not those of the whole timeline.</summary>
    (CellFill Fill, CellBorder Border) TimeTile(SlicerStyle style, SlicerStylePart part) =>
        (style[part]?.Fill != null ? TimePart(style, part).Fill : CellFill.None, style[part]?.Border ?? new CellBorder());

    /// <summary>
    /// A fill as Excel gives a timeline's tiles: a gradient changes slowly at first, with the power 1.85 of the way
    /// (measured row by row in the styles Light1 to Light6).
    /// </summary>
    void Blended(CellFill fill, double x0, double y0, double x1, double y1)
    {
        if (fill.Gradient is not { Path: false, Stops: [var one, var other] } gradient || x1 <= x0)
        {
            Painted(fill, x0, y0, x1, y1);
            return;
        }
        var (from, to) = (Color(one.Color, RgbColor.Black), Color(other.Color, RgbColor.Black));
        const int Steps = 8;
        var stops = new List<DrawingStop>();
        for (var i = 0; i <= Steps; i++)
        {
            var share = Math.Pow((double)i / Steps, 1.85);
            stops.Add(new DrawingStop((double)i / Steps, new RgbColor(from.R + (to.R - from.R) * share, from.G + (to.G - from.G) * share, from.B + (to.B - from.B) * share)));
        }
        Shape(new DrawingGradient(stops, gradient.Degree, true, null, (0, 0, 0, 0), (0, 0, 0, 0), true), x0, y0, x1 - x0, y1 - y0);
    }

    /// <summary>The width of a text in a timeline's font, in pixels.</summary>
    double WidthOf(string text, CellFont font) => TimeFont(font).Data.Width(text, kerning: false) * SizeOf(font);

    static ResolvedFont TimeFont(CellFont font) => PrintMetrics.Font("Aptos Narrow", 2, font.Bold, font.Italic);

    /// <summary>The size of a font in the device's pixels, not rounded.</summary>
    double SizeOf(CellFont font) => font.Size / Pt * device.Percent / 100;

    /// <summary>
    /// As much of a timeline's text as has room: whole words of it, without the blank after them, or letters where the first
    /// word is too long, with three dots after them; the first letter also where the dots are too much then.
    /// </summary>
    string Trimmed(string text, CellFont font, double room)
    {
        var left = room - WidthOf("...", font);
        var (width, words, letters) = (0.0, 0, 0);
        for (var i = 0; i < text.Length;)
        {
            var next = i + (char.IsHighSurrogate(text[i]) && i + 1 < text.Length ? 2 : 1);
            if (text[i] == ' ' && i > 0 && text[i - 1] != ' ' && width <= left)
                words = i;
            width += WidthOf(text[i..next], font);
            if (i == 0 && width > room)
                return "";
            if (width <= left || i == 0)
                letters = next;
            if (width > room)
                return text[..(words > 0 ? words : letters)] + "...";
            i = next;
        }
        return text;
    }

    /// <summary>
    /// A text of a timeline from a place on its baseline, without lines below or through it. Its words begin where the widths
    /// of its font put them; on the screen the letters of a word have whole pixels, as many as at the whole size next to theirs.
    /// </summary>
    void Wide(string text, CellFont font, double from, double baseline)
    {
        if (text.Length == 0)
            return;
        var (data, size, color) = (TimeFont(font).Data, SizeOf(font), Color(font.Color, Ink));
        var pixels = device.OnPaper ? size : Math.Max(1, Math.Round(size, MidpointRounding.AwayFromZero));
        var positions = new double[text.Length + 1];
        // Where the next letter stands as the font has it, and as it is drawn.
        var (ideal, at) = (0.0, 0.0);
        for (var i = 0; i < text.Length; i++)
        {
            if (!device.OnPaper && i > 0 && text[i] != ' ' && text[i - 1] == ' ')
                at = Math.Round(ideal);
            positions[i] = at * Pt;
            var letter = char.IsHighSurrogate(text[i]) && i + 1 < text.Length ? 2 : 1;
            var width = data.Width(text.Substring(i, letter), kerning: false);
            ideal += width * size;
            at += device.OnPaper ? width * size : Math.Round(width * pixels, MidpointRounding.AwayFromZero);
            if (letter == 2)
                positions[++i] = at * Pt;
        }
        positions[text.Length] = at * Pt;
        items.Add(new TextItem(text, from * Pt, positions, baseline * Pt, data, pixels * Pt, color) { Bold = font.Bold, Italic = font.Italic, Width = at * Pt, Features = Plain });
    }

    /// <summary>The sign of the button that clears a timeline's filter: a small filled funnel with a cross.</summary>
    void ClearFunnel((double Left, double Top, double Size) at, bool filtered)
    {
        var (x, y, scale) = (at.Left, at.Top, at.Size / 15);
        var (funnel, cross) = filtered ? (Rgb(0x727272), Rgb(0xD65532)) : (Rgb(0xB8B8B8), Rgb(0xB7B7B7));
        items.Add(new PathsItem(
        [
            new PathItem(Path(x, y, scale, true, (0, 0), (11, 0), (11, 1.4), (7, 5.6), (7, 11), (4, 11), (4, 5.6), (0, 1.4)), funnel, null, 0),
            new PathItem(Path(x, y, scale, true, (5, 6), (6.3, 6), (6.3, 10), (5, 10)), White, null, 0),
            new PathItem(Path(x, y, scale, false, (7, 7.5), (14.5, 14.5)), null, cross, 1.5 * scale * Pt),
            new PathItem(Path(x, y, scale, false, (14.5, 7.5), (7, 14.5)), null, cross, 1.5 * scale * Pt),
        ]));
    }

    /// <summary>The grips at both ends of the period, by which it is made longer or shorter: shown while the mouse is over the timeline.</summary>
    void Handles((DateTime First, DateTime Last) period, TimelineLayout layout)
    {
        foreach (var (at, right) in new[] { (layout.At((period.First - layout.First).TotalDays), false), (layout.At((period.Last - layout.First).TotalDays + 1), true) })
        {
            if (layout.Handle(at, right) is not { } box)
                continue;
            var stops = new List<DrawingStop>();
            for (var i = 0; i <= 8; i++)
            {
                var tone = (0xC0 + (0x66 - 0xC0) * Math.Pow(i / 8.0, 1.85)) / 255;
                stops.Add(new DrawingStop(i / 8.0, new RgbColor(tone, tone, tone)));
            }
            var had = items;
            items = [];
            var (wide, round) = (box.Right - box.Left, Math.Round(4 * layout.Unit));
            Shape(new DrawingGradient(stops, 90, true, null, (0, 0, 0, 0), (0, 0, 0, 0), true), box.Left, layout.TilesTop, wide, layout.TilesBottom - layout.TilesTop);
            var (drawn, definitions) = (items.Where(i => i is not DefsItem).ToList(), items.Where(i => i is DefsItem));
            items = had;
            items.AddRange(definitions);
            // The outer corners are round: each row begins where the circle does.
            for (var row = 0.0; row < round; row++)
            {
                var inset = Math.Round(round - Math.Sqrt(round * round - (round - row - 0.5) * (round - row - 0.5)));
                foreach (var y in new[] { layout.TilesTop + row, layout.TilesBottom - row - 1 })
                    Cut(right ? box.Left : box.Left + inset, y, right ? box.Right - inset : box.Right, y + 1, drawn);
            }
            Cut(box.Left, layout.TilesTop + round, box.Right, layout.TilesBottom - round, drawn);
            var dot = Math.Max(1, Math.Round(2 * layout.Unit));
            var x = right ? box.Right - Math.Round(3 * layout.Unit) - dot + 1 : box.Left + Math.Round(3 * layout.Unit) - 1;
            for (var i = 0; i < 3; i++)
                Rect(x, layout.TilesTop + Math.Round((4 + 3 * i) * layout.Unit), dot, dot, Rgb(0xDDDDDD));
        }
    }

    void TimeBar(TimelineCache cache, SlicerStyle style, TimelineLayout layout, double line, double half)
    {
        var (top, bottom, wide, unit) = (layout.BarTop, layout.BarBottom, layout.ButtonWidth, layout.Unit);
        // The period as a pale band: the color of its tiles, nearly white.
        if (!layout.ButtonsBeside && Shown(cache, layout) is var (from, to))
        {
            var (a, b) = (Math.Max(layout.InBar(from), layout.ContentLeft + wide + 2 * line), Math.Min(layout.InBar(to), layout.ContentRight - wide - 2 * line));
            if (!device.OnPaper)
                (a, b) = (Math.Round(a), Math.Round(b));
            if (b > a && TimeTile(style, SlicerStylePart.SelectedTimeBlock).Fill is var tile && (tile.Gradient is { Stops: [var stop, ..] } ? stop.Color : tile.Foreground) is { } color && styles.Resolve(color) is { } rgb)
                Rect(a, top + Rounded(4 * unit), b - a, Rounded(7 * unit), Rgb(Paled(rgb)));
        }
        foreach (var left in new[] { layout.ContentLeft, layout.ContentRight - wide })
        {
            Boxed(left, left + wide);
            var forward = left > layout.ContentLeft;
            var (apex, foot) = forward ? (left + 9.8 * unit, left + 4.9 * unit) : (left + 5 * unit, left + 10 * unit);
            items.Add(new PathsItem([new PathItem(Path(0, 0, 1, true, (foot, top + 4 * unit), (apex, top + 8 * unit), (foot, top + 12 * unit)), BoxArrow, null, 0)]));
        }
        if (layout.Thumb is { } thumb)
            Boxed(thumb.Left, thumb.Right);

        double Rounded(double pixels) => device.OnPaper ? pixels : Math.Round(pixels);

        void Boxed(double left, double right)
        {
            var (x0, y0, x1, y1) = (left - half, top - half, right - half + line, bottom - half + line);
            Rect(x0, y0, x1 - x0, y1 - y0, White);
            Rect(x0, y0, x1 - x0, line, BoxLine);
            Rect(x0, y1 - line, x1 - x0, line, BoxLine);
            Rect(x0, y0 + line, line, y1 - y0 - 2 * line, BoxLine);
            Rect(x1 - line, y0 + line, line, y1 - y0 - 2 * line, BoxLine);
        }
    }

    /// <summary>A color of the same hue and saturation nine tenths of the way to white (4472C4 gives D9E1F2, ED7D31 gives FBE1D0).</summary>
    static uint Paled(uint rgb)
    {
        var (r, g, b) = ((rgb >> 16 & 0xFF) / 255.0, (rgb >> 8 & 0xFF) / 255.0, (rgb & 0xFF) / 255.0);
        var (most, least) = (Math.Max(r, Math.Max(g, b)), Math.Min(r, Math.Min(g, b)));
        var light = (most + least) / 2;
        // The share of the hue in a color of this saturation at a lightness of 0.9.
        var spread = most - least;
        var saturation = spread == 0 ? 0 : spread / (1 - Math.Abs(2 * light - 1));
        var wanted = saturation * (1 - Math.Abs(2 * 0.9 - 1));
        uint Part(double value) => (uint)Math.Clamp(Math.Round((0.9 + (spread == 0 ? 0 : (value - light) / spread * wanted)) * 255), 0, 255);
        return Part(r) << 16 | Part(g) << 8 | Part(b);
    }
}
