using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Vba.Forms;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Vba.Dialogs;

/// <summary>
/// Draws a dialog and its controls as MSForms does. Everything is laid out in whole pixels at 96 to an inch, as it is there, and drawn as rectangles and texts that keep their
/// edges at any scale. Places, edges and colors were read from pictures of Excel's dialogs (tests/corpus/xlsx/questions/dialogs/looks.bas).
/// </summary>
sealed partial class FormPainter
{
    readonly Dialog? dialog;
    readonly BookFonts fonts;
    readonly double unit;
    List<SceneItem> items = [];

    /// <summary>What keeps the pictures shown: the control may have another one before the scene is drawn.</summary>
    object? keeps;

    /// <summary>Where the control that is drawn begins, in pixels of the window, how large it is there, and how much larger it is drawn than it is.</summary>
    int left, top, width, height;
    double zoom = 1;

    FormPainter(Dialog? dialog, BookFonts fonts, double scale) => (this.dialog, this.fonts, unit) = (dialog, fonts, 0.75 * scale);

    internal static PageScene Render(Dialog dialog, double scale)
    {
        var painter = new FormPainter(dialog, dialog.Fonts, Math.Clamp(scale, 0.01, 100));
        var (wide, high) = FormSizes.SizeOf(dialog.Root);
        painter.Paint(dialog.Root);
        return painter.Scene(wide, high);
    }

    /// <summary>The list a combo box has dropped, from its own left top.</summary>
    internal static PageScene RenderList(Dialog dialog, FormControl control, double scale)
    {
        var painter = new FormPainter(dialog, dialog.Fonts, Math.Clamp(scale, 0.01, 100));
        var place = FormSizes.ListInWindow(control);
        (painter.zoom, painter.width, painter.height) = (FormSizes.Placed(control).Scale, place.Width, place.Height);
        painter.Dropped(control);
        return painter.Scene(place.Width, place.Height);
    }

    /// <summary>One control alone, from its own left top: one that stands on a sheet.</summary>
    internal static PageScene RenderAlone(FormControl control, double scale)
    {
        var painter = new FormPainter(control.Dialog, control.Site.Fonts, Math.Clamp(scale, 0.01, 100));
        var (wide, high) = FormSizes.SizeOf(control);
        painter.PaintAt(control, new FormArea(0, 0, wide, high), 1);
        return painter.Scene(wide, high);
    }

    PageScene Scene(int wide, int high)
    {
        var scene = new PageScene { Number = 1, Paper = "dialog", Width = wide * unit, Height = high * unit, Fonts = fonts.Locator, Keeps = keeps };
        scene.Items.AddRange(items);
        return scene;
    }

    // ---------------------------------------------------------------- the tree

    void Paint(FormControl control)
    {
        var area = FormSizes.InWindow(control);
        if (area.Width > 0 && area.Height > 0)
            PaintAt(control, area, FormSizes.Placed(control).Scale);
    }

    void PaintAt(FormControl control, FormArea area, double scale)
    {
        var before = (left, top, width, height, zoom);
        (left, top, width, height, zoom) = (area.X, area.Y, area.Width, area.Height, scale);
        switch (control.Kind)
        {
            case VbaControlKind.Form or VbaControlKind.Frame or VbaControlKind.Page:
                Holder(control);
                break;
            case VbaControlKind.Label or VbaControlKind.Image:
                Label(control);
                break;
            case VbaControlKind.CommandButton or VbaControlKind.ToggleButton:
                Button(control);
                break;
            case VbaControlKind.CheckBox or VbaControlKind.OptionButton:
                Choice(control);
                break;
            case VbaControlKind.TextBox or VbaControlKind.ComboBox or VbaControlKind.RefEdit:
                TextBox(control);
                break;
            case VbaControlKind.ListBox:
                ListBox(control);
                break;
            case VbaControlKind.ScrollBar or VbaControlKind.SpinButton:
                Bars(control, FormParts.BarsOf(control));
                break;
            case VbaControlKind.TabStrip or VbaControlKind.MultiPage:
                Tabs(control);
                break;
        }
        (left, top, width, height, zoom) = before;
    }

    /// <summary>The controls in a dialog, a frame or a page, cut at its inside. Frames and multipages have windows of their own, which lie over the others.</summary>
    void Inner(FormControl holder)
    {
        var inside = FormSizes.Inside(holder);
        Clipped(At(inside.X), Down(inside.Y), Size(inside.Width), Size(inside.Height), () =>
        {
            foreach (var isWindow in (ReadOnlySpan<bool>)[false, true])
            {
                foreach (var control in holder.Controls)
                {
                    if (control.Kind is VbaControlKind.Frame or VbaControlKind.MultiPage == isWindow && control.IsVisible)
                        Paint(control);
                }
            }
        });
    }

    // ---------------------------------------------------------------- places

    /// <summary>A place of the control in the window: so many of its own pixels from its left.</summary>
    int At(double x) => left + Size(x);

    int Down(double y) => top + Size(y);

    int Size(double length) => zoom == 1 ? (int)length : (int)Math.Round(length * zoom, MidpointRounding.AwayFromZero);

    // ---------------------------------------------------------------- shapes, all in pixels of the window

    void Rect(int x, int y, int wide, int high, uint color)
    {
        if (wide > 0 && high > 0)
            items.Add(new RectItem(x * unit, y * unit, wide * unit, high * unit, FormColors.Rgb(color)));
    }

    void Clipped(int x, int y, int wide, int high, Action draw)
    {
        if (wide <= 0 || high <= 0)
            return;
        var outer = items;
        items = [];
        draw();
        if (items.Count > 0)
            outer.Add(new ClipItem(x * unit, y * unit, wide * unit, high * unit, items));
        items = outer;
    }

    /// <summary>A line around a rectangle, inside of it: the left and upper ones in one color, the right and lower ones, which have the corners, in another.</summary>
    void Edge(int x, int y, int wide, int high, uint upper, uint lower, int thick = 1)
    {
        if (wide <= 0 || high <= 0)
            return;
        Rect(x, y, wide - thick, thick, upper);
        Rect(x, y + thick, thick, high - 2 * thick, upper);
        Rect(x + wide - thick, y, thick, high, lower);
        Rect(x, y + high - thick, wide - thick, thick, lower);
    }

    /// <summary>Two lines around a rectangle, as most controls have: the outer and the inner, each with its upper and lower color. At a zoom of 150 percent the outer is two pixels wide.</summary>
    void Edges(int x, int y, int wide, int high, uint upper, uint lower, uint innerUpper, uint innerLower)
    {
        var (outer, both) = (Math.Max(1, Size(1)), Math.Max(2, Size(2)));
        Edge(x, y, wide, high, upper, lower, outer);
        Edge(x + outer, y + outer, wide - 2 * outer, high - 2 * outer, innerUpper, innerLower, both - outer);
    }

    /// <summary>What stands out: a button, a thumb.</summary>
    void Raised(int x, int y, int wide, int high) => Edges(x, y, wide, high, FormColors.White, FormColors.Dark, FormColors.Light, FormColors.Shadow);

    void Pressed(int x, int y, int wide, int high) => Edges(x, y, wide, high, FormColors.Dark, FormColors.White, FormColors.Shadow, FormColors.Light);

    /// <summary>The border of a control: its effect, else its line.</summary>
    void Border(FormControl control, int x, int y, int wide, int high)
    {
        const uint white = FormColors.White, light = FormColors.Light, shadow = FormColors.Shadow, dark = FormColors.Dark;
        switch (control.SpecialEffect)
        {
            case 1:
                Edges(x, y, wide, high, light, dark, white, shadow);
                break;
            case 2:
                Edges(x, y, wide, high, shadow, white, dark, light);
                break;
            case 3:
                Edges(x, y, wide, high, shadow, white, white, shadow);
                break;
            case 6:
                Edges(x, y, wide, high, light, dark, dark, light);
                break;
            default:
                if (control.BorderStyle != 0)
                    Edge(x, y, wide, high, FormColors.Of(control.BorderColor), FormColors.Of(control.BorderColor), Math.Max(1, Size(1)));
                break;
        }
    }

    /// <summary>Two colors in turn, pixel by pixel, the first where the sum of a pixel's places is even.</summary>
    void Checkered(int x, int y, int wide, int high, uint even, uint odd)
    {
        if (wide <= 0 || high <= 0 || (long)wide * high > 1 << 24)
            return;
        var pixels = new byte[wide * high * 4];
        for (var row = 0; row < high; row++)
        {
            for (var column = 0; column < wide; column++)
            {
                var color = (x + column + y + row & 1) == 0 ? even : odd;
                var at = (row * wide + column) * 4;
                (pixels[at], pixels[at + 1], pixels[at + 2], pixels[at + 3]) = ((byte)(color >> 16), (byte)(color >> 8), (byte)color, 255);
            }
        }
        items.Add(new BitmapItem(x * unit, y * unit, wide * unit, high * unit, wide, high, pixels));
    }

    /// <summary>The dotted line around what has the keys: every second pixel of a rectangle's rim, those whose places add up to an odd number (measured).</summary>
    void Dotted(int x, int y, int wide, int high, uint color = FormColors.Black, uint? between = null)
    {
        if (wide <= 0 || high <= 0)
            return;
        void Dot(int px, int py)
        {
            if ((px + py & 1) != 0)
                Rect(px, py, 1, 1, color);
            else if (between is { } other)
                Rect(px, py, 1, 1, other);
        }

        for (var i = 0; i < wide; i++)
        {
            Dot(x + i, y);
            if (high > 1)
                Dot(x + i, y + high - 1);
        }
        for (var i = 1; i < high - 1; i++)
        {
            Dot(x, y + i);
            if (wide > 1)
                Dot(x + wide - 1, y + i);
        }
    }

    /// <summary>A sign from rows of letters, each letter a color, others nothing; every pixel of it is stretched with the control.</summary>
    void Sign(string[] rows, int x, int y, Func<char, uint?> colorOf)
    {
        for (var row = 0; row < rows.Length; row++)
        {
            var line = rows[row];
            for (var from = 0; from < line.Length;)
            {
                var to = from + 1;
                while (to < line.Length && line[to] == line[from])
                    to++;
                if (colorOf(line[from]) is { } color)
                    Rect(x + Size(from), y + Size(row), Size(to) - Size(from), Size(row + 1) - Size(row), color);
                from = to;
            }
        }
    }

    enum Direction
    {
        Up, Down, Left, Right,
    }

    /// <summary>
    /// The arrow in a button: lines of 1, 3, 5 pixels and so on. How many follows from the button: a quarter of its size across, and a third of what is left of the other;
    /// it stands in the middle (measured with buttons from 9 to 40 pixels).
    /// </summary>
    void Arrow(int x, int y, int wide, int high, Direction to, uint color, bool isEnabled)
    {
        var isUpright = to is Direction.Up or Direction.Down;
        var (along, across) = isUpright ? (high, wide) : (wide, high);
        var lines = Math.Min((int)Math.Round(across / 4.0, MidpointRounding.AwayFromZero), (along - 2) / 3);
        if (lines <= 0)
            return;
        var (begin, middle) = ((along - lines + 1) / 2, isUpright ? (across - 1) / 2 : across / 2);
        void Draw(int dx, int dy, uint ink)
        {
            for (var i = 0; i < lines; i++)
            {
                var half = to is Direction.Up or Direction.Left ? i : lines - 1 - i;
                if (isUpright)
                    Rect(x + dx + middle - half, y + dy + begin + i, 2 * half + 1, 1, ink);
                else
                    Rect(x + dx + begin + i, y + dy + middle - half, 1, 2 * half + 1, ink);
            }
        }

        if (!isEnabled)
            Draw(1, 1, FormColors.White);
        Draw(0, 0, isEnabled ? color : FormColors.Shadow);
    }

    // ---------------------------------------------------------------- texts

    /// <summary>The font of a control as large as it is drawn.</summary>
    FormFont Font(FormControl control) => FormFont.Of(control, zoom);

    /// <summary>A line of text from a place, its upper edge given.</summary>
    /// <param name="control">The control whose font it has.</param>
    /// <param name="text">The text.</param>
    /// <param name="x">Where it begins, in pixels of the window.</param>
    /// <param name="y">The upper edge of the line.</param>
    /// <param name="color">Its color.</param>
    void Text(FormControl control, string text, int x, int y, uint color)
    {
        if (text.Length == 0)
            return;
        var font = Font(control);
        var places = new double[text.Length + 1];
        var advance = 0;
        for (var i = 0; i < text.Length; i++)
        {
            var units = char.IsHighSurrogate(text[i]) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]) ? 2 : 1;
            for (var n = 0; n < units; n++)
                places[i + n] = advance * unit;
            advance += font.Width(text.AsSpan(i, units));
            i += units - 1;
        }
        places[^1] = advance * unit;
        var shown = text.Contains('\t') ? text.Replace('\t', ' ') : text;
        var baseline = y + font.Ascent;
        if (shown.AsSpan().Trim(' ').Length > 0)
        {
            items.Add(new TextItem(shown, x * unit, places, baseline * unit, font.Face.Data, font.Pixels * unit, FormColors.Rgb(color))
            {
                Bold = font.IsBold, Italic = font.IsItalic, Width = advance * unit, Features = SheetPainter.Plain,
            });
        }
        if (control.Font.IsUnderlined)
            Rect(x, baseline + font.LineBelow, advance, font.LineThickness, color);
        if (control.Font.IsStruckThrough)
            Rect(x, baseline - Math.Max(1, (int)Math.Round(font.Pixels * 0.27)), advance, font.LineThickness, color);
    }

    /// <summary>A line of a caption: grey with a white copy below where the control is off, and a line under the letter that leads to it.</summary>
    void Caption(FormControl control, string text, int x, int y, uint color, int letter = -1)
    {
        void Draw(int dx, uint ink)
        {
            Text(control, text, x + dx, y + dx, ink);
            Underscore(control, text, x + dx, y + dx, ink, letter);
        }

        if (control.IsEnabled)
        {
            Draw(0, color);
            return;
        }
        Draw(1, FormColors.White);
        Draw(0, FormColors.Shadow);
    }

    void Underscore(FormControl control, string text, int x, int y, uint color, int letter)
    {
        if (letter < 0 || letter >= text.Length || control.Font.IsUnderlined)
            return;
        var font = Font(control);
        Rect(x + font.Width(text.AsSpan(0, letter)), y + font.Ascent + font.LineBelow, font.Width(text.AsSpan(letter, 1)), font.LineThickness, color);
    }

    /// <summary>Where the letter of an accelerator stands in a caption: the first one like it, a capital before a small one (as Windows marks it); -1 for none.</summary>
    static int LetterIn(string caption, string accelerator)
    {
        if (accelerator.Length == 0)
            return -1;
        var same = caption.IndexOf(accelerator[0], StringComparison.Ordinal);
        return same >= 0 ? same : caption.IndexOf(accelerator[..1], StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>A caption in several lines from a place on, each set in a room by TextAlign (1 left, 2 in the middle, 3 right).</summary>
    void Lines(FormControl control, string text, List<FormLine> lines, int x, int y, int room, int align)
    {
        var font = Font(control);
        var letter = LetterIn(text, control.Accelerator);
        var color = FormColors.Of(control.ForeColor);
        for (var i = 0; i < lines.Count; i++)
        {
            var line = text.Substring(lines[i].Start, lines[i].Length);
            if (align != 1 && i + 1 < lines.Count)
                line = line.TrimEnd(' ');
            var spare = room - font.Width(line);
            Caption(control, line, x + (align == 1 ? 0 : align == 2 ? (int)Math.Floor(spare / 2.0) : spare), y + i * font.Height, color, letter - lines[i].Start);
        }
    }
}
