using System.Globalization;
using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// Draws form controls as Excel 16 draws them on the screen, measured in pictures of its window at 75, 100, 130 and 200
/// percent: with lines of one pixel whatever the zoom, and signs of 12 or 13 pixels that are stretched with it. The signs
/// are given below as rows of pixels. A control that is not enabled looks like any other.
/// </summary>
sealed partial class ControlPainter
{
    static readonly RgbColor White = new(1, 1, 1), Black = RgbColor.Black;
    static readonly RgbColor Face = Rgb(0xF0F0F0), Shadow = Rgb(0xA0A0A0), Dark = Rgb(0x646464), Chosen = Rgb(0x0078D4), Border = Rgb(0x828790), Thumb = Rgb(0x858585), ThumbEdge = Rgb(0x929292), ThumbEnd = Rgb(0x939393);

    static RgbColor Rgb(uint rgb) => new((rgb >> 16 & 0xFF) / 255.0, (rgb >> 8 & 0xFF) / 255.0, (rgb & 0xFF) / 255.0);

    readonly SheetDevice device;
    readonly SheetControl control;
    readonly ControlPart pressed;
    readonly OpenedList? opened;
    readonly double zoom, pt;
    readonly int left, top, right, bottom;
    /// <summary>The edges as they lie between pixels, by which texts are placed.</summary>
    readonly double x0, y0, x1, y1;
    /// <summary>
    /// Whether the control stands on a sheet from right to left, where its parts lie as in a mirror: the sign of a check
    /// box at the right, with its text at the left edge, the title of a group box towards the right, the bar of a list and
    /// the button of a drop-down list at the left and their entries at the right (measured). Texts keep their alignment,
    /// plates their shadows; a scroll bar lies as elsewhere, but on paper.
    /// </summary>
    readonly bool turned;
    readonly List<SceneItem> items = [];

    ControlPainter(SheetDevice device, SheetControl control, ControlPart pressed, double left, double top, double right, double bottom, OpenedList? opened = null)
    {
        (this.device, this.control, this.pressed, this.opened) = (device, control, pressed, opened);
        // On paper too the measures are pixels of the screen, so many of which are one of the printer's.
        (zoom, pt) = (device.Percent / 100 * (device.OnPaper ? 0.75 / device.Point : 1), device.Point);
        (x0, y0, x1, y1) = (left, top, right, bottom);
        (this.left, this.top, this.right, this.bottom) = (Round(left), Round(top), Round(right), Round(bottom));
        turned = device.Sheet.HasCells && device.Sheet.View.RightToLeft;
    }

    /// <summary>Where a part so wide begins that is laid out from a pixel on.</summary>
    int Across(int x, int width) => turned ? left + right + 1 - x - width : x;

    static int Round(double value) => (int)Math.Floor(value + 0.5);

    int Scaled(double pixels) => Round(pixels * zoom);

    /// <summary>The items of a control whose edges lie at pixels of a screen.</summary>
    public static List<SceneItem> OnScreen(SheetDevice device, SheetControl control, double left, double top, double right, double bottom, ControlPart pressed = ControlPart.None)
    {
        var painter = new ControlPainter(device, control, pressed, left, top, right, bottom);
        painter.Paint();
        return painter.items;
    }

    void Paint()
    {
        if (right <= left || bottom <= top)
            return;
        switch (control.Kind)
        {
            case ControlKind.Button:
                Button();
                break;
            case ControlKind.CheckBox or ControlKind.OptionButton:
                Check();
                break;
            case ControlKind.GroupBox:
                Group();
                break;
            case ControlKind.Label:
                Texts(x0);
                break;
            case ControlKind.ListBox:
                List();
                break;
            case ControlKind.DropDown:
                Drop();
                break;
            case ControlKind.ScrollBar:
                Bar(left, top, right, bottom);
                break;
            case ControlKind.Spinner:
                Spinner();
                break;
            case ControlKind.EditBox:
                Edit();
                break;
            case ControlKind.Dialog:
                Dialog();
                break;
        }
    }

    // ---------------------------------------------------------------- pixels

    void Rect(double x, double y, double width, double height, RgbColor color)
    {
        if (width > 0 && height > 0)
            items.Add(new RectItem(x * pt, y * pt, width * pt, height * pt, color));
    }

    /// <summary>A line of a pixel around a rectangle, its lower right corner a pixel of the line itself.</summary>
    void Frame(int x0, int y0, int x1, int y1, RgbColor color) => Frame(x0, y0, x1, y1, color, color);

    /// <summary>A line of a pixel around a rectangle, in one color above and at the left and in another below and at the right, which has the corners between them.</summary>
    void Frame(int x0, int y0, int x1, int y1, RgbColor first, RgbColor last)
    {
        Rect(x0, y0, x1 - x0, 1, first);
        Rect(x0, y0 + 1, 1, y1 - y0 - 1, first);
        Rect(x0, y1, x1 - x0 + 1, 1, last);
        Rect(x1, y0, 1, y1 - y0, last);
    }

    /// <summary>
    /// A sunken field: shadowed above and at the left, light below and at the right, in two lines each. The outer light one
    /// is white and shows only on another ground (measured on a dialog sheet).
    /// </summary>
    void Sunken(int x0, int y0, int x1, int y1, RgbColor ground, RgbColor? inner = null)
    {
        Rect(x0, y0, x1 - x0, y1 - y0, ground);
        Frame(x0, y0, x1, y1, Shadow, White);
        Frame(x0 + 1, y0 + 1, x1 - 1, y1 - 1, inner ?? Dark, Face);
    }

    /// <summary>A raised plate, or one pushed in.</summary>
    void Raised(int x0, int y0, int x1, int y1, bool down)
    {
        Rect(x0, y0, x1 - x0 + 1, y1 - y0 + 1, Face);
        if (down)
        {
            Frame(x0, y0, x1, y1, Dark, White);
            Frame(x0 + 1, y0 + 1, x1 - 1, y1 - 1, Shadow, Face);
            return;
        }
        Frame(x0, y0, x1, y1, White, Dark);
        Frame(x0 + 1, y0 + 1, x1 - 1, y1 - 1, Face, Shadow);
    }

    /// <summary>The rows of a sign of 13 by 13 pixels for a flat check box: # is black, . the field in it.</summary>
    static readonly string[] CheckBox =
    [
        "#############", "#...........#", "#...........#", "#...........#", "#...........#", "#...........#", "#...........#", "#...........#", "#...........#", "#...........#", "#...........#", "#...........#", "#############",
    ];

    /// <summary>
    /// One of 12 by 12 for a sunken check box: a for the shadow, e for the darker one, o for the light edge. The last row and
    /// column are a white edge beyond those, which shows only on another ground.
    /// </summary>
    static readonly string[] SunkenCheckBox =
    [
        "aaaaaaaaaaaa.", "aeeeeeeeeeeo.", "ae.........o.", "ae.........o.", "ae.........o.", "ae.........o.", "ae.........o.", "ae.........o.", "ae.........o.", "ae.........o.", "ae.........o.", "aooooooooooo.", ".............",
    ];

    /// <summary>The mark in either, from its third row and column on.</summary>
    static readonly string[] Mark = ["......#", ".....##", "#...###", "##.###.", "#####..", ".###...", "..#...."];

    static readonly string[] OptionButton =
    [
        "    .###.    ", "  .##...##.  ", " .#.......#. ", " #.........# ", ".#.........#.", "#...........#", "#...........#", "#...........#", ".#.........#.", " #.........# ", " .#.......#. ", "  .##...##.  ", "    .###.    ",
    ];

    static readonly string[] SunkenOptionButton =
    [
        "    aaaa     ", "  aeeeeeea   ", " aea.....ea  ", " ea.......a  ", "ae.........a.", "ae.........a.", "ae.........a.", "ae.........a.", " e.........a.", " ae.......a. ", "  aa.....ao. ", "    aaaaa..  ", "    .....    ",
    ];

    /// <summary>The dots of the two kinds.</summary>
    static readonly string[] Dot = ["  ###  ", " ##### ", "#######", "#######", "#######", " ##### ", "  ###  "];

    static readonly string[] SunkenDot = ["  aaa  ", " ##### ", "a#####a", "a#####a", "a#####a", " ##### ", "  aaa  "];

    /// <summary>
    /// A sign of pixels stretched to a size, as Windows stretches a bitmap: enlarged by repeating pixels, made smaller so
    /// that black ones stay.
    /// </summary>
    /// <param name="edge">How many pixels the last row and column take beyond the size, where they are the edge of a sunken sign.</param>
    void Sign(string[] rows, int x, int y, int size, int edge = 0)
    {
        var from = edge > 0 ? rows.Length - 1 : rows.Length;
        var paths = new Dictionary<char, StringBuilder>();
        char At(int column, int row)
        {
            if (column >= size || row >= size)
                return rows[row >= size ? from : (int)((row + 0.5) * from / size)][column >= size ? from : (int)((column + 0.5) * from / size)];
            if (size >= from)
                return rows[(int)((row + 0.5) * from / size)][(int)((column + 0.5) * from / size)];
            var (r0, r1, c0, c1) = (row * from / size, Math.Max(row * from / size + 1, (row + 1) * from / size), column * from / size, Math.Max(column * from / size + 1, (column + 1) * from / size));
            for (var r = r0; r < r1; r++)
            {
                for (var c = c0; c < c1; c++)
                {
                    if (rows[r][c] == '#')
                        return '#';
                }
            }
            return rows[r0][c0];
        }
        for (var row = 0; row < size + edge; row++)
        {
            for (var column = 0; column < size + edge;)
            {
                var c = At(column, row);
                var end = column + 1;
                while (end < size + edge && At(end, row) == c)
                    end++;
                if (c != ' ')
                {
                    if (!paths.TryGetValue(c, out var path))
                        paths[c] = path = new StringBuilder();
                    path.Append(CultureInfo.InvariantCulture, $"M{(x + column) * pt:0.####} {(y + row) * pt:0.####}H{(x + end) * pt:0.####}V{(y + row + 1) * pt:0.####}H{(x + column) * pt:0.####}Z");
                }
                column = end;
            }
        }
        items.Add(new PathsItem([.. paths.Select(p => new PathItem(p.Value.ToString(), p.Key switch { '#' => Black, 'a' => Shadow, 'e' => Dark, 'o' => Face, _ => White }, null, 0))]));
    }

    /// <summary>A sign with another laid into it from its third row and column on; a place that is empty in the second shows the first.</summary>
    static string[] With(string[] sign, string[] mark, char empty)
    {
        var made = sign.Select(r => r.ToCharArray()).ToArray();
        for (var r = 0; r < mark.Length; r++)
        {
            for (var c = 0; c < mark[r].Length; c++)
            {
                if (mark[r][c] != empty)
                    made[r + 3][c + 3] = mark[r][c];
            }
        }
        return [.. made.Select(r => new string(r))];
    }

    /// <summary>The checkered field of a check box that is neither on nor off.</summary>
    static string[] Checkered(string[] sign, int from, int size)
    {
        var made = sign.Select(r => r.ToCharArray()).ToArray();
        for (var r = 0; r < size; r++)
        {
            for (var c = 0; c < size; c++)
                made[r + from][c + from] = (r + c) % 2 == 0 ? '#' : '.';
        }
        return [.. made.Select(r => new string(r))];
    }

    // ---------------------------------------------------------------- texts

    /// <summary>
    /// The control's text, from a place on, broken into lines as wide as the whole control: beside the sign of a check box
    /// it reaches as much farther than the control's right edge. Lines that do not
    /// fit whole are left out, but for the first, and the others stand where they would without them (a check box 40
    /// pixels high shows two of the four lines of its text, centered). The letters are as wide as their outlines are, not
    /// fitted to pixels as in cells; the baselines lie on whole pixels. Excel sets the text of a label lower than at the
    /// top of its box where the zoom is above 100 percent, by up to 7 pixels at 200, so that it cuts it: that is not done here.
    /// </summary>
    void Texts(double from, double shift = 0)
    {
        var runs = control.TextRuns;
        if (runs.Count == 0)
            return;
        if (InDialog)
        {
            Typed(runs, from, shift);
            return;
        }
        var laid = runs.Select(r => new Laid(this, r, outlines: true)).ToList();
        var inset = ControlText.Insets(control.Kept.Stand ?? control.Kept.Anchor);
        var (begin, end, room) = (from + inset.Left * zoom, from + x1 - x0 - inset.Right * zoom, y1 - y0 - (inset.Top + inset.Bottom) * zoom);
        var lines = TextLines.Break([.. laid.Select(l => new TextSpan(l.Text, l.Widths, 0))], (int)Math.Max(1, (end - begin) / laid[0].Unit));
        var heights = lines.Select(line => (Above: Tallest(line, l => l.Ascent), Below: Tallest(line, l => l.Descent))).ToList();
        var (count, high) = (0, 0.0);
        while (count < lines.Count && (count == 0 || high + heights[count].Above + heights[count].Below <= room))
        {
            high += heights[count].Above + heights[count].Below;
            count++;
        }
        var y = control.VerticalTextAlignment switch { VerticalAlignment.Center or VerticalAlignment.Distributed => (y0 + y1 - high) / 2, VerticalAlignment.Bottom => y1 - inset.Bottom * zoom - high, _ => y0 + inset.Top * zoom } + shift;
        var drawn = new List<SceneItem>();
        for (var i = 0; i < count; i++)
        {
            var width = lines[i].Width * laid[0].Unit;
            var x = control.TextAlignment switch { HorizontalAlignment.Center or HorizontalAlignment.Distributed => (begin + end - width) / 2, HorizontalAlignment.Right => end - width, _ => begin } + shift;
            var baseline = Baseline(y + heights[i].Above);
            foreach (var piece in lines[i].Pieces)
                laid[piece.Run].Draw(piece.Start, piece.Length, x + piece.X * laid[0].Unit, baseline, drawn);
            y += heights[i].Above + heights[i].Below;
        }
        items.Add(new ClipItem(left * pt, top * pt, (right - left + 1 + from - x0) * pt, (bottom - top + 1) * pt, drawn));

        double Tallest(TextLine line, Func<Laid, double> part) => line.Pieces.Count > 0 ? line.Pieces.Max(p => part(laid[p.Run])) : part(laid[Math.Max(0, line.Feed)]);
    }

    /// <summary>The pixel a baseline lies on that falls between two (measured in 24 texts at four zooms: a third of a pixel counts as a whole one).</summary>
    static double Baseline(double y) => Math.Floor(y + 0.65);

    /// <summary>A run of a text with its font as large as it is drawn.</summary>
    sealed class Laid
    {
        readonly ControlPainter painter;
        readonly CellFont look;
        readonly ResolvedFont font;
        readonly double size, raise;
        readonly RgbColor color;

        /// <param name="outlines">Whether the letters are as wide as their outlines, as in the texts of controls; else they are fitted to pixels, as in lists.</param>
        public Laid(ControlPainter painter, RichTextRun run, bool outlines)
        {
            (this.painter, look, Text) = (painter, run.Font, run.Text);
            var book = painter.device.Sheet.Workbook;
            var name = PrintMetrics.FamilyOf(look, book.Styles);
            font = PrintMetrics.Font(name, look.Family, look.Bold, look.Italic);
            var small = look.VerticalAlign == FontVerticalAlign.Baseline ? 1 : 2.0 / 3;
            var full = look.Size * 96 / 72 * painter.zoom;
            if (outlines)
            {
                // Hundredths of a pixel at 100 percent.
                (Unit, size) = (painter.zoom / 100, full * small);
                Widths = book.TextMeasurer.Font(name, look.Family, look.Size * small * 100, look.Bold, look.Italic);
                (Ascent, Descent) = (font.Data.Ascent * full, font.Data.Descent * full);
            }
            else
            {
                (Unit, size) = (1, painter.device.FontPixels(look.Size));
                Widths = book.TextMeasurer.Font(name, look.Family, size * 0.75, look.Bold, look.Italic);
                (Ascent, Descent) = font.Data.GdiMetrics((int)size);
            }
            raise = look.VerticalAlign switch { FontVerticalAlign.Superscript => full / 3, FontVerticalAlign.Subscript => -full / 6, _ => 0 };
            color = look.Color is { } given && book.Styles.Resolve(given) is { } rgb ? Rgb(rgb) : Black;
        }

        public string Text { get; }

        public FontWidths Widths { get; }

        /// <summary>The pixels one of the widths' units is.</summary>
        public double Unit { get; }

        public double Ascent { get; }

        public double Descent { get; }

        public double Width => Widths.Width(Text) * Unit;

        public void Draw(int start, int length, double x, double baseline, List<SceneItem> drawn, RgbColor? ink = null)
        {
            var text = Text.Substring(start, length);
            var (pt, positions, at) = (painter.pt, new double[length + 1], 0);
            for (var i = 0; i < length; i++)
            {
                positions[i] = at * Unit * pt;
                if (char.IsHighSurrogate(text[i]) && i + 1 < length && char.IsLowSurrogate(text[i + 1]))
                {
                    positions[++i] = at * Unit * pt;
                    at += Widths.Width(char.ConvertToUtf32(text[i - 1], text[i]));
                }
                else
                    at += Widths.Width(text[i]);
            }
            positions[length] = at * Unit * pt;
            drawn.Add(new TextItem(text, x * pt, positions, (baseline - raise) * pt, font.Data, size * pt, ink ?? color) { Bold = look.Bold, Italic = look.Italic, Width = positions[length], Features = SheetPainter.Plain });
            var thick = Math.Max(1, Math.Round(font.Data.UnderlineThickness * size));
            void Line(double y) => drawn.Add(new RectItem(x * pt, y * pt, positions[length], thick * pt, ink ?? color));
            var under = baseline + Math.Max(1, Math.Round(font.Data.UnderlinePosition * size - thick / 2));
            if (look.Underline != UnderlineStyle.None)
                Line(under);
            if (look.Underline is UnderlineStyle.Double or UnderlineStyle.DoubleAccounting)
                Line(under + 2 * thick);
            if (look.Strike)
                Line(Math.Round(baseline - raise - size * 0.3));
        }
    }

    // ---------------------------------------------------------------- the kinds

    void Button()
    {
        var down = pressed == ControlPart.Face;
        Raised(left, top, right, bottom, down);
        Texts(x0, down ? 1 : 0);
    }

    /// <summary>The fill and the line of a check box or an option button.</summary>
    void Ground()
    {
        var look = control.Drawing.Look;
        if (look.Fill is { } fill && device.Sheet.Workbook.Styles.Resolve(fill) is { } ground)
            Rect(left, top, right - left + 1, bottom - top + 1, Rgb(ground));
        // The line runs around the control's pixels, as wide as it is at the zoom; a new control has one too thin to be seen.
        if (look.LineColor is { } line && look.Lined && device.Sheet.Workbook.Styles.Resolve(line) is { } edge && look.LineWidth * 96 / 72 * zoom is >= 0.1 and var thick)
        {
            Rect(left - thick, top - thick, right - left + 1 + 2 * thick, thick, Rgb(edge));
            Rect(left - thick, bottom + 1, right - left + 1 + 2 * thick, thick, Rgb(edge));
            Rect(left - thick, top, thick, bottom - top + 1, Rgb(edge));
            Rect(right + 1, top, thick, bottom - top + 1, Rgb(edge));
        }
    }

    void Check()
    {
        Ground();
        var sunken = control.ThreeD;
        var check = control.Kind == ControlKind.CheckBox;
        var sign = check ? sunken ? SunkenCheckBox : CheckBox : sunken ? SunkenOptionButton : OptionButton;
        sign = control.State switch
        {
            ControlState.On => check ? With(sign, Mark, '.') : With(sign, sunken ? SunkenDot : Dot, ' '),
            ControlState.Mixed => sunken ? Checkered(sign, 3, 7) : Checkered(sign, 1, 11),
            _ => sign,
        };
        // The sign stands in the middle of the height at 100 percent, half a pixel lower, and is stretched from there.
        var size = sunken ? 12 : 13;
        var (wide, edge) = (Math.Max(3, Scaled(size)), sunken ? Math.Max(1, Scaled(13) - Scaled(12)) : 0);
        Sign(sign, Across(left + Scaled(5), wide), top + Scaled((Round((y1 - y0) / zoom) - size + 1) / 2), wide, edge);
        Texts(turned ? x0 : x0 + 19 * zoom);
    }

    /// <summary>
    /// A frame with its title over the upper line, which leaves out some pixels before it and behind it. The places are
    /// those measured at 100, 130 and 200 percent: the line ends 8, 10 and 16 pixels from the left, the title begins at
    /// 12.6, 16.4 and 25.8, and the line goes on 10.3, 12.5 and 17.6 pixels behind it. The baseline of the title is 7
    /// pixels below the line, 5 at 75 and 9 at 130 percent.
    /// </summary>
    List<Laid> Titles() => [.. control.TextRuns.Select(r => new Laid(this, r, outlines: true))];

    double TitleStart => x0 + 13.2 * zoom - 0.6;

    /// <summary>Where the upper line of a group box goes on behind its title.</summary>
    int TitleEnd(List<Laid> title) => Math.Min(right, Round(TitleStart + title.Sum(r => r.Width) + 6.7 * zoom + 3.6));

    void Group()
    {
        var laid = Titles();
        if (laid.Count == 0)
        {
            Title(left, left);
            return;
        }
        // On a dialog sheet it stands a pixel higher and farther to the right (measured at 100 percent).
        var (at, drawn) = (turned ? x0 + x1 - TitleStart - laid.Sum(r => r.Width) : TitleStart + (InDialog ? 1 : 0), new List<SceneItem>());
        foreach (var run in laid)
        {
            run.Draw(0, run.Text.Length, at, Baseline(y0 + (InDialog ? 6 : 7) * zoom), drawn);
            at += run.Width;
        }
        var (begins, ends) = (left + Scaled(8), TitleEnd(laid));
        Title(turned ? Across(ends, 0) : begins, turned ? Across(begins, 0) : ends);
        // A title longer than the box goes on beyond it.
        items.AddRange(drawn);

        // The frame, whose upper line leaves out the title.
        void Title(int before, int after)
        {
            if (control.ThreeD)
            {
                // Etched: a dark line with a light one beside it.
                Edge(left + 1, top + 1, White);
                Edge(left, top, Shadow);
                return;
            }
            Edge(left, top, Black);

            void Edge(int x0, int y0, RgbColor color)
            {
                var (x1, y1) = control.ThreeD ? (x0 + right - left - 1, y0 + bottom - top - 1) : (right, bottom);
                if (before > left)
                    Rect(x0, y0, before - left, 1, color);
                Rect(after + x0 - left, y0, x1 - after - x0 + left + 1, 1, color);
                Rect(x0, y0, 1, y1 - y0 + 1, color);
                Rect(x1, y0, 1, y1 - y0 + 1, color);
                Rect(x0, y1, x1 - x0 + 1, 1, color);
            }
        }
    }

    static readonly CellFont EntryFont = new() { Name = "Segoe UI", Size = 8 };

    /// <summary>What the frame of a list takes of its height, measured at 75, 100, 130 and 200 percent: 3, 2, 3 and 4 pixels.</summary>
    int ListFrame => Round(2 * zoom) + (zoom < 1 ? 1 : 0);

    /// <summary>
    /// How a list lies: how wide its frame is, from where to where its bar goes, the entries it shows from the first one
    /// on, of how many, how high each is, and where the first begins below the list's top.
    /// </summary>
    readonly record struct ListPlan(int Edge, int Bar, int BarEnd, int Top, int Bottom, int First, int Shown, int Count, double Pitch, double Begin);

    ListPlan Plan(int count)
    {
        var sunken = opened == null && control.ThreeD;
        var edge = sunken ? 2 : 1;
        var shown = opened?.Shown ?? control.Kept.Lines((y1 - y0) / zoom);
        // The bar is as wide as the screen's at the zoom, inside the frame; a line of white stays before it.
        return new ListPlan(edge, right - Scaled(22) + (sunken ? 0 : 1), sunken ? right - 1 : right, top + edge, bottom - (sunken ? 1 : 0),
            (opened?.First ?? control.FirstEntry) - 1, shown, count, (bottom - top - ListFrame) / (double)shown, 0.6 + ListFrame / 2.0);
    }

    /// <summary>
    /// The entries that fit into the height share it, each a little higher than at 13 pixels: six of a list 82 pixels
    /// high begin 2, 15, 28, 42, 55 and 68 pixels below its top.
    /// </summary>
    void List()
    {
        var sunken = opened == null && control.ThreeD;
        if (sunken)
            Sunken(left, top, right, bottom, White);
        else
        {
            Rect(left, top, right - left + 1, bottom - top + 1, White);
            Frame(left, top, right, bottom, Black);
        }
        var entries = control.Items;
        var chosen = opened is { } open ? [open.Marked] : control.SelectedEntries.ToHashSet();
        var (edge, bar, last, begins, stop, first, shown, _, pitch, begin) = Plan(entries.Count);
        var drawn = new List<SceneItem>();
        // An open list without a bar has the room of the bar for its entries.
        // On a dialog sheet they cover the darker line at the left.
        var beside = InDialog ? 1 : edge;
        if (InDialog && sunken)
            Rect(left + 1, top + 2, 1, bottom - top - 2, White);
        var (from, to) = (left + beside, opened != null && entries.Count <= shown ? right : bar - 1);
        for (var i = 0; i < shown && first + i < entries.Count; i++)
        {
            var (above, below) = (top + Round(begin + i * pitch), top + Round(begin + (i + 1) * pitch));
            var on = chosen.Contains(first + i + 1);
            if (on)
            {
                // The first begins at the frame.
                var start = i == 0 ? top + edge : above;
                drawn.Add(new RectItem(Across(from, to - from) * pt, start * pt, (to - from) * pt, (below - start) * pt, Chosen));
            }
            Entry(entries[first + i], left + beside + Scaled(4), above, pitch, on ? White : null, drawn);
        }
        items.Add(new ClipItem(Across(from, to - from) * pt, (top + 1) * pt, (to - from) * pt, (bottom - top - 1) * pt, drawn));
        if (opened != null && entries.Count <= shown)
            return;
        // Turned, it leaves the line of white between itself and the frame.
        if (turned)
            (bar, last) = (Across(last, 0) + 1, Across(bar, 0) + 1);
        Rect(bar, begins, last - bar, stop - begins, Face);
        if (entries.Count > shown)
            Knob(bar, begins, last, stop, true, shown / (double)entries.Count, (double)first / (entries.Count - shown));
        else
        {
            // Between the room of the arrows a bar without a thumb is a pixel narrower at both sides.
            var arrow = last - bar + 1;
            Rect(bar, begins + arrow, 1, stop - begins - 2 * arrow, White);
            Rect(last - 1, begins + arrow, 1, stop - begins - 2 * arrow, White);
        }
    }

    /// <summary>The text of an entry, in the middle of a height from a pixel on; it ends as far from the other edge where the control is turned.</summary>
    void Entry(string text, double x, double y, double height, RgbColor? ink, List<SceneItem> drawn)
    {
        if (text.Length == 0)
            return;
        var laid = new Laid(this, new RichTextRun(text, EntryFont), outlines: false);
        laid.Draw(0, text.Length, turned ? left + right + 2 - x - laid.Width : x, y + Math.Floor((height - laid.Ascent - laid.Descent) / 2) + laid.Ascent, drawn, ink);
    }

    /// <summary>
    /// The thumb of a bar so thick and so long: where it begins between the arrows' room at the bar's ends and how long it
    /// is; as much of the room as a part of all is shown, 9 pixels at the least. Null for a bar without room for one.
    /// </summary>
    static (int At, int Length, int Room)? ThumbOf(int thick, int along, double part, double share)
    {
        var room = along - 2 * (thick + 1);
        var length = Math.Max(9, (int)(room * part));
        return room < length ? null : (thick + 1 + (int)((room - length) * Math.Clamp(share, 0, 1)), length, room);
    }

    /// <summary>
    /// The thumb of a bar: 14 pixels thinner than the bar and at least one, in its middle, between two arrows' room at its
    /// ends, which Excel leaves empty.
    /// </summary>
    void Knob(int x0, int y0, int x1, int y1, bool upright, double part, double share)
    {
        var (thick, along) = upright ? (x1 - x0, y1 - y0) : (y1 - y0, x1 - x0);
        var wide = Math.Max(1, thick - 14);
        if (ThumbOf(thick, along, part, share) is not var (at, length, _))
            return;
        var across = (thick - wide) / 2;
        if (upright)
        {
            Rect(x0 + across, y0 + at, wide, length, Thumb);
            Rect(x0 + across, y0 + at, wide, 1, ThumbEdge);
            Rect(x0 + across, y0 + at + length - 1, wide, 1, ThumbEdge);
            Rect(x0 + across + wide - 1, y0 + at + length - 1, 1, 1, ThumbEnd);
            return;
        }
        Rect(x0 + at, y0 + across, length, wide, Thumb);
        Rect(x0 + at + length - 1, y0 + across, 1, wide, ThumbEnd);
    }

    void Bar(int x0, int y0, int x1, int y1)
    {
        // Its first line stays white, which shows on another ground.
        var upright = !control.Horizontal;
        Rect(x0, y0, x1 - x0 + 1, y1 - y0 + 1, White);
        if (upright)
            Rect(x0 + 1, y0, x1 - x0, y1 - y0 + 1, Face);
        else
            Rect(x0, y0 + 1, x1 - x0 + 1, y1 - y0, Face);
        Knob(upright ? x0 + 1 : x0, upright ? y0 : y0 + 1, x1 + 1, y1 + 1, upright, 0, BarShare);
    }

    /// <summary>How far a scroll bar stands between its least and its greatest number.</summary>
    double BarShare => control.Minimum is var least && control.Maximum is var most && most > least ? (double)(control.Value - least) / (most - least) : 0;

    /// <summary>The triangle of an arrow in a button.</summary>
    void Arrow(int x0, int y0, int width, int height, bool up)
    {
        var rows = (Math.Min(width, height) + 3) / 4;
        var x = x0 + (width - (2 * rows - 1)) / 2;
        var y = y0 + (height - rows) / 2 + (up ? 0 : 1);
        for (var i = 0; i < rows; i++)
        {
            var wide = 2 * (up ? i : rows - 1 - i) + 1;
            Rect(x + rows - 1 - wide / 2, y + i, wide, 1, Black);
        }
    }

    /// <summary>The raised plate with an arrow of a spinner and a drop-down list, or one pushed in.</summary>
    void Plate(int x0, int y0, int x1, int y1, bool down)
    {
        Rect(x0, y0, x1 - x0 + 1, y1 - y0 + 1, Face);
        if (down)
        {
            Frame(x0, y0, x1, y1, Shadow);
            return;
        }
        Frame(x0, y0, x1, y1, Face, Black);
        Frame(x0 + 1, y0 + 1, x1 - 1, y1 - 1, White, Shadow);
    }

    void Spinner()
    {
        var (wide, high) = (right - left + 1, bottom - top + 1);
        var upper = high / 2;
        if (control.ThreeD)
        {
            Plate(left, top, right, top + upper - 1, pressed == ControlPart.Back);
            Plate(left, top + upper, right, bottom, pressed == ControlPart.Forth);
            Arrow(left, top, wide, upper, true);
            Arrow(left, top + upper, wide, high - upper, false);
            return;
        }
        // Flat: a frame with a line across its middle.
        Frame(left, top, right, bottom, Black);
        Rect(left, top + upper - 1, wide, 1, Black);
        Arrow(left + 1, top + 1, wide - 2, upper - 2, true);
        Arrow(left + 1, top + upper, wide - 2, high - upper - 1, false);
    }

    void Drop()
    {
        var sunken = control.ThreeD;
        int x0, y0, x1, y1;
        if (sunken)
        {
            Sunken(left, top, right, bottom, White);
            // The button covers the dark line above it, but not on a dialog sheet.
            (x0, y0, x1, y1) = (right - 1 - (bottom - top - 2), top + (InDialog ? 2 : 1), right - 2, bottom - 2);
        }
        else
        {
            Rect(left, top, right - left + 1, bottom - top + 1, White);
            Frame(left, top, right, bottom, Border);
            (x0, y0, x1, y1) = (right - (bottom - top - 1), top + 1, right - 1, bottom - 1);
        }
        x0 = Math.Max(left + 1, x0);
        if (control.Value is > 0 and var chosen && control.Items is var entries && chosen <= entries.Count)
        {
            var drawn = new List<SceneItem>();
            Entry(entries[chosen - 1], left + (sunken ? 2 : 1) + Scaled(4), top + 1, bottom - top, null, drawn);
            items.Add(new ClipItem(Across(left + 1, x0 - left - 1) * pt, (top + 1) * pt, (x0 - left - 1) * pt, (bottom - top - 1) * pt, drawn));
        }
        (x0, x1) = (Across(x0, x1 + 1 - x0), Across(x0, x1 + 1 - x0) + x1 - x0);
        Plate(x0, y0, x1, y1, pressed == ControlPart.Face);
        Arrow(x0, y0, x1 - x0 + 1, y1 - y0 + 1, false);
    }
}
