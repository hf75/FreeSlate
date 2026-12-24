using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba.Dialogs;

// The kinds of controls, each as pictures of Excel's dialogs show them.
sealed partial class FormPainter
{
    // ---------------------------------------------------------------- dialogs, frames, pages, labels, pictures

    /// <summary>A dialog, a frame or a page: its ground and picture, its border with the caption of a frame in the upper line, its scroll bars and its controls.</summary>
    void Holder(FormControl control)
    {
        // The controls of a sheet stand on what the sheet shows.
        if (control.Kind == VbaControlKind.Form && dialog?.Document != null)
        {
            Inner(control);
            return;
        }
        Rect(left, top, width, height, control.Kind == VbaControlKind.Page ? FormColors.Face : FormColors.Of(control.BackColor));
        var (inside, border) = (FormSizes.Inside(control), FormSizes.BorderOf(control));
        if (control.Picture != null)
        {
            // In the middle it stands by the whole size of the control from where its controls begin, so a frame's stands lower by half its caption (measured).
            var (from, upper) = FormSizes.OriginOf(control);
            var isMiddle = control.Kind == VbaControlKind.Frame && control.PictureAlignment == 2 && control.PictureSizeMode == 0;
            Clipped(At(inside.X), Down(inside.Y), Size(inside.Width), Size(inside.Height), () =>
                Picture(control, At((int)from), Down((int)upper), isMiddle ? width : Size(inside.Width), isMiddle ? height : Size(inside.Height)));
        }
        var line = FormSizes.LineOf(control);
        Border(control, left, Down(line), width, height - Size(line));
        if (FormSizes.HasCaption(control))
        {
            // The line is left out from 8 pixels behind the border to 5 behind the text, which begins 11 behind the border (measured).
            var (text, font) = (control.Caption.ReplaceLineEndings(" "), Font(control));
            var from = At(border + 8);
            var to = Math.Min(left + width - Size(border + 4), At(border + 11) + font.Width(text) + Size(5));
            Rect(from, top, to - from, font.Height, FormColors.Of(control.BackColor));
            var color = control.IsEnabled ? FormColors.Of(control.ForeColor) : FormColors.Dark;
            Clipped(from, top, to - from, font.Height, () =>
            {
                Text(control, text, At(border + 11), top, color);
                Underscore(control, text, At(border + 11), top, color, LetterIn(text, control.Accelerator));
            });
        }
        Inner(control);
        Bars(control, FormParts.BarsOf(control));
    }

    void Label(FormControl control)
    {
        if (control.BackStyle == 1)
            Rect(left, top, width, height, FormColors.Of(control.BackColor));
        var border = FormSizes.BorderOf(control);
        var (x, y, wide, high) = (At(border), Down(border), width - 2 * Size(border), height - 2 * Size(border));
        Clipped(x, y, wide, high, () =>
        {
            if (control.Kind == VbaControlKind.Image)
                Picture(control, x, y, wide, high);
            else if (control.Picture == null)
                // A line in the middle stands two pixels further left than halves would have it, one at the right ends two before the border (measured).
                Lines(control, control.Caption, Font(control).Break(control.Caption, control.WordWrap ? Math.Max(1, wide) : int.MaxValue), x - (control.TextAlign == 1 ? 0 : Size(2)), y, wide, control.TextAlign);
            else
                Content(control, x, y, wide, high, control.TextAlign, 0);
        });
        Border(control, left, top, width, height);
    }

    // ---------------------------------------------------------------- buttons and boxes to choose

    void Button(FormControl control)
    {
        var isPushed = dialog?.IsPushed(control) == true;
        var (isOn, isNeither) = (control.Kind == VbaControlKind.ToggleButton && control.State == true, control.Kind == VbaControlKind.ToggleButton && control.State == null);
        var ground = FormColors.Of(control.BackColor);
        if (isOn || isNeither)
            Checkered(left, top, width, height, FormColors.White, ground);
        else if (control.BackStyle == 1)
            Rect(left, top, width, height, ground);
        // The command button with the keys has a black line around it, inside of its size.
        var rim = control.HasFocus && control.Kind == VbaControlKind.CommandButton ? Size(1) : 0;
        if (rim > 0)
            Edge(left, top, width, height, FormColors.Black, FormColors.Black, rim);
        if (isPushed || isOn)
            Pressed(left + rim, top + rim, width - 2 * rim, height - 2 * rim);
        else
            Raised(left + rim, top + rim, width - 2 * rim, height - 2 * rim);
        var moved = isPushed || isOn ? 1 : 0;
        // The caption is cut 6 pixels from all sides (measured: a button of 26 by 16 pixels shows nothing of three dots).
        var side = control.Picture == null ? Size(6) : Size(2);
        Clipped(left + side + moved, top + side + moved, width - 2 * side, height - 2 * side, () => Content(control, left + moved, top + moved, width, height, 2, Size(12)));
        if (control.HasFocus)
            Dotted(left + Size(4), top + Size(4), width - 2 * Size(4), height - 2 * Size(4));
    }

    /// <summary>
    /// A caption with a picture beside it. The text takes 5 pixels more than it is wide and 4 more than its lines are high, the picture stands a pixel beside that, and both
    /// together stand in the middle (measured with all positions; a button without a caption keeps the room for one).
    /// </summary>
    /// <param name="control">The control.</param>
    /// <param name="x">The left of the room for both.</param>
    /// <param name="y">Its upper edge.</param>
    /// <param name="wide">Its width.</param>
    /// <param name="high">Its height.</param>
    /// <param name="align">Where both stand from left to right: 1, 2 in the middle, 3.</param>
    /// <param name="beside">What the lines do not take of the width.</param>
    void Content(FormControl control, int x, int y, int wide, int high, int align, int beside)
    {
        var font = Font(control);
        var picture = PictureOf(control);
        var (pictureWide, pictureHigh) = picture == null ? (0, 0) : (Size(picture.Width), Size(picture.Height));
        var (place, along) = (control.PicturePosition / 3, control.PicturePosition % 3);
        var room = Math.Max(1, wide - beside - (picture != null && place < 2 ? pictureWide + 1 : 0));
        var lines = font.Break(control.Caption, control.WordWrap ? room : int.MaxValue);
        var text = 0;
        foreach (var line in lines)
            text = Math.Max(text, font.Width(control.Caption.AsSpan(line.Start, line.Length).TrimEnd(' ')));
        var (cellWide, cellHigh) = (text + Size(5), lines.Count * font.Height + Size(4));
        int Middle(int all, int one) => (int)Math.Floor((all - one) / 2.0);
        int Begin(int one) => align switch { 1 => 0, 2 => Middle(wide, one), _ => wide - one };
        if (picture == null)
        {
            // Alone the text stands in the middle, a pixel further left; one with no room begins where it is cut (measured; in a toggle button half a pixel counts down, in others up).
            var spare = high - lines.Count * font.Height;
            var (first, upper) = (align == 2 ? Math.Max(beside / 2, Middle(wide, text + Size(2))) : Begin(text), control.Kind == VbaControlKind.ToggleButton ? (int)Math.Ceiling(spare / 2.0) : Middle(spare, 0));
            Lines(control, control.Caption, lines, x + first, y + upper, text, align);
            return;
        }
        var (textX, textY, pictureX, pictureY) = (0, 0, 0, 0);
        if (place < 2)
        {
            // Beside each other: 0 the picture at the left, 1 at the right; above, in the middle, below.
            var (blockWide, blockHigh) = (pictureWide + Size(1) + cellWide, Math.Max(pictureHigh, cellHigh));
            var (from, upper) = (x + Begin(blockWide), y + Middle(high, blockHigh));
            (textX, pictureX) = place == 0 ? (from + pictureWide + Size(1), from) : (from, from + cellWide + Size(1));
            int Across(int one) => along switch { 0 => 0, 1 => Middle(blockHigh, one), _ => blockHigh - one };
            (textY, pictureY) = (upper + Across(cellHigh), upper + Across(pictureHigh));
        }
        else if (place < 4)
        {
            var (blockWide, blockHigh) = (Math.Max(pictureWide, cellWide), pictureHigh + Size(1) + cellHigh);
            var (from, upper) = (x + Begin(blockWide), y + Middle(high, blockHigh));
            (textY, pictureY) = place == 2 ? (upper + pictureHigh + Size(1), upper) : (upper, upper + cellHigh + Size(1));
            int Across(int one) => along switch { 0 => 0, 1 => Middle(blockWide, one), _ => blockWide - one };
            (textX, pictureX) = (from + Across(cellWide), from + Across(pictureWide));
        }
        else
            (textX, textY, pictureX, pictureY) = (x + Begin(cellWide), y + Middle(high, cellHigh), x + Begin(pictureWide), y + Middle(high, pictureHigh));
        Draw(control, picture, pictureX, pictureY, pictureWide, pictureHigh);
        Lines(control, control.Caption, lines, textX, textY, text, align);
    }

    // The signs, a letter for each color: s and d the shadows, l a light edge, W the field.
    static readonly string[] Box =
    [
        "ssssssssssssW", "sddddddddddlW", "sdWWWWWWWWWlW", "sdWWWWWWWWWlW", "sdWWWWWWWWWlW", "sdWWWWWWWWWlW", "sdWWWWWWWWWlW", "sdWWWWWWWWWlW", "sdWWWWWWWWWlW", "sdWWWWWWWWWlW",
        "sdWWWWWWWWWlW", "slllllllllllW", "eeeeeeeeeeeee",
    ];

    static readonly string[] FlatBox =
    [
        "DDDDDDDDDDDDD", "DDDDDDDDDDDDD", "DDWWWWWWWWWDD", "DDWWWWWWWWWDD", "DDWWWWWWWWWDD", "DDWWWWWWWWWDD", "DDWWWWWWWWWDD", "DDWWWWWWWWWDD", "DDWWWWWWWWWDD", "DDWWWWWWWWWDD",
        "DDWWWWWWWWWDD", "DDDDDDDDDDDDD", "DDDDDDDDDDDDD",
    ];

    static readonly string[] Mark = [".......#.", "......##.", ".#...###.", ".##.###..", ".#####...", "..###....", "...#....."];

    static readonly string[] Circle =
    [
        "    ssss    ", "  ssddddss  ", " sddWWWWddW ", " sdWWWWWWlW ", "sdWWWWWWWWlW", "sdWWWWWWWWlW", "sdWWWWWWWWlW", "sdWWWWWWWWlW", " sdWWWWWWlW ", " sllWWWWllW ", "  WWllllWW  ", "    WWWW    ",
    ];

    static readonly string[] FlatCircle =
    [
        "    DDDD    ", "  DDDDDDDD  ", " DDDWWWWDDD ", " DDWWWWWWDD ", "DDWWWWWWWWDD", "DDWWWWWWWWDD", "DDWWWWWWWWDD", "DDWWWWWWWWDD", " DDWWWWWWDD ", " DDDWWWWDDD ", "  DDDDDDDD  ", "    DDDD    ",
    ];

    static readonly string[] Dot = [".##.", "####", "####", ".##."];

    /// <summary>The box of a check box, 13 pixels, or the circle of an option button, 12, with its mark, from a place in the window.</summary>
    void Sign(bool isOption, bool isFlat, bool? state, bool isEnabled, bool isPushed, int x, int y)
    {
        var field = isEnabled && !isPushed ? FormColors.White : FormColors.Face;
        uint? Color(char letter) => letter switch
        {
            's' => FormColors.Shadow, 'd' => FormColors.Dark, 'l' => FormColors.Light, 'D' => FormColors.Frame, 'W' => field, 'e' => FormColors.White, _ => null,
        };
        // The circle's outer edge is white where the letters touch the ground, which is no field.
        Sign(isOption ? isFlat ? FlatCircle : Circle : isFlat ? FlatBox : Box, x, y, Color);
        var ink = isEnabled ? FormColors.Black : FormColors.Shadow;
        if (isOption)
        {
            if (state == null)
                Checkered(x + Size(3), y + Size(3), Size(9) - Size(3), Size(9) - Size(3), (x + Size(3) + y + Size(3) & 1) == 0 ? field : FormColors.Face, (x + Size(3) + y + Size(3) & 1) == 0 ? FormColors.Face : field);
            if (state != false)
                Sign(Dot, x + Size(4), y + Size(4), c => c == '#' ? state == null ? FormColors.Shadow : ink : null);
        }
        else if (state == null)
        {
            Checkered(x + Size(2), y + Size(2), Size(11) - Size(2), Size(11) - Size(2), (x + Size(2) + y + Size(2) & 1) == 0 ? field : FormColors.Face, (x + Size(2) + y + Size(2) & 1) == 0 ? FormColors.Face : field);
            Sign(Mark, x + Size(2), y + Size(3), c => c == '#' ? FormColors.Shadow : null);
        }
        else if (state == true)
            Sign(Mark, x + Size(2), y + Size(3), c => c == '#' ? ink : null);
    }

    /// <summary>A check box or an option button: the sign in the middle of the height, its text 17 pixels from the left, or before the sign.</summary>
    void Choice(FormControl control)
    {
        if (control.BackStyle == 1)
            Rect(left, top, width, height, FormColors.Of(control.BackColor));
        var (wide, high) = FormSizes.SizeOf(control);
        var isOption = control.Kind == VbaControlKind.OptionButton;
        var isBehind = control.Alignment == 1;
        var signY = (int)Math.Floor((high - 13) / 2.0);
        Sign(isOption, control.SpecialEffect == 0, control.State, control.IsEnabled, dialog?.IsPushed(control) == true, At(isBehind ? isOption ? 2 : 1 : wide - 14), Down(signY));
        var font = Font(control);
        var room = Math.Max(1, width - Size(18));
        var x = isBehind ? At(17) : At(2);
        if (control.Picture != null)
        {
            Clipped(x, top, room, height, () => Content(control, x, top, room, height, 1, 0));
            return;
        }
        var lines = font.Break(control.Caption, control.WordWrap ? room : int.MaxValue);
        var y = top + (int)Math.Floor((height - lines.Count * font.Height) / 2.0);
        Clipped(left, top, width, height, () => Lines(control, control.Caption, lines, x, y, isBehind ? room : room - Size(2), control.TextAlign));
        if (!control.HasFocus)
            return;
        var text = 0;
        foreach (var line in lines)
            text = Math.Max(text, font.Width(control.Caption.AsSpan(line.Start, line.Length).TrimEnd(' ')));
        Dotted(x - 1, y - Size(2), Math.Min(text + Size(5), width - Size(17)), lines.Count * font.Height + Size(4));
    }

    // ---------------------------------------------------------------- texts

    /// <summary>A text box or a combo box: its lines cut at the border, what is selected on a ground of its own under letters that stay as they are, the button, the scroll bars.</summary>
    void TextBox(FormControl control)
    {
        var edit = control.Edit!;
        if (control.BackStyle == 1)
            Rect(left, top, width, height, FormColors.Of(control.BackColor));
        var (border, area, font) = (FormSizes.BorderOf(control), FormSizes.TextOf(control), Font(control));
        var bars = FormParts.BarsOf(control);
        var right = FormSizes.HasDropButton(control) ? FormSizes.Bar : 0;
        var wide = width - 2 * Size(border) - Size(right) - (bars.Down is { } d ? Size(d.Area.Width) : 0);
        var high = height - 2 * Size(border) - (bars.Across is { } a ? Size(a.Area.Height) : 0);
        var color = control.IsEnabled ? FormColors.Of(control.ForeColor) : FormColors.Shadow;
        var showsSelection = edit.Start != edit.End && (control.HasFocus || !edit.HidesSelection) && control.IsEnabled;
        // Below, the text is cut where its room ends, two pixels before the border.
        Clipped(At(border), Down(border), wide, high - Size(FormSizes.TextTop), () =>
        {
            for (var i = edit.FirstLine; i < edit.Lines.Count; i++)
            {
                var y = Down(area.Y) + (i - edit.FirstLine) * font.Height;
                if (y >= top + height)
                    break;
                var line = edit.Lines[i];
                var shown = edit.Shown(line.Start, line.Length);
                var x = At(area.X + edit.Offset(i) - edit.ScrollX);
                if (showsSelection && edit.Start < Math.Max(line.End, line.Start + 1) && edit.End > line.Start)
                {
                    var (from, to) = (Math.Clamp(edit.Start - line.Start, 0, shown.Length), Math.Clamp(edit.End - line.Start, 0, shown.Length));
                    var begin = font.Width(shown.AsSpan(0, from));
                    var length = font.Width(shown.AsSpan(from, to - from));
                    // The end of a line that is selected too shows as a small piece.
                    if (edit.End > line.End && i + 1 < edit.Lines.Count && length == 0)
                        length = font.Width(" ");
                    Rect(x + begin, y, length, font.Height, FormColors.Selected);
                }
                Text(control, shown, x, y, color);
            }
        });
        if (right > 0)
            DropButton(control, FormSizes.DropOf(control));
        Bars(control, bars);
        Border(control, left, top, width, height);
    }

    internal static FormCaret? CaretOf(Dialog dialog)
    {
        if (dialog.Focus is not { Edit: { } edit, IsEnabled: true } control || edit.Start != edit.End || control.Kind == VbaControlKind.ComboBox && control.Rows!.Style == 2)
            return null;
        var (area, (x, y, scale)) = (FormSizes.TextOf(control), FormSizes.Placed(control));
        var (across, line, height) = (edit.CaretX, edit.CaretLine, FormFont.Of(control).Height);
        var (left, top) = (area.X + edit.Offset(line) - edit.ScrollX + across, area.Y + (line - edit.FirstLine) * height);
        // A box may be lower than its first line, and has it nevertheless.
        if (left < FormSizes.BorderOf(control) || left > area.Right + 1 || line < edit.FirstLine || line > edit.FirstLine && top + height > area.Bottom + 1)
            return null;
        return new((x + left * scale) * 0.75, (y + top * scale) * 0.75, height * scale * 0.75);
    }

    /// <summary>The button of a combo box with its sign: none, an arrow, three dots or a line (DropButtonStyle).</summary>
    void DropButton(FormControl control, FormArea area)
    {
        var (x, y, wide, high) = (At(area.X), Down(area.Y), Size(area.Width), Size(area.Height));
        var isDown = dialog is { Pressed: { Control: { } pressed, Part: FormPart.Drop } } && pressed == control || dialog?.Dropped == control;
        ButtonOf(control, x, y, wide, high, isDown);
        var moved = isDown ? 1 : 0;
        var color = control.IsEnabled ? FormColors.Black : FormColors.Shadow;
        switch (control.Edit!.DropButtonStyle)
        {
            case 1:
                Arrow(x + moved, y + moved, wide, high, Direction.Down, color, control.IsEnabled);
                break;
            case 2:
                foreach (var dot in (ReadOnlySpan<int>)[4, 7, 10])
                    Rect(x + moved + Size(dot), y + moved + high - Size(6), Size(2), Size(2), color);
                break;
            case 3:
                Rect(x + moved + Size(5), y + moved + high - Size(6), Size(6), Size(2), color);
                break;
        }
    }

    /// <summary>A button of a scroll bar or a combo box: raised, or flat with a line around while the mouse holds it down.</summary>
    void ButtonOf(FormControl control, int x, int y, int wide, int high, bool isDown)
    {
        var ground = control.Bar != null ? FormColors.Of(control.BackColor) : FormColors.Face;
        Rect(x, y, wide, high, ground);
        if (isDown)
            Edge(x, y, wide, high, FormColors.Shadow, FormColors.Shadow, Math.Max(1, Size(1)));
        // One with a color of its own has it on the outer edge, and black below (measured).
        else if (ground != FormColors.Face)
            Edges(x, y, wide, high, ground, FormColors.Black, FormColors.White, FormColors.Shadow);
        else
            Edges(x, y, wide, high, FormColors.Light, FormColors.Dark, FormColors.White, FormColors.Shadow);
    }

    // ---------------------------------------------------------------- scroll bars

    void Bars(FormControl control, (FormBarPlace? Down, FormBarPlace? Across) bars, bool isDropped = false)
    {
        if (bars.Down is { } down)
            ScrollBar(control, down);
        if (bars.Across is { } across)
            ScrollBar(control, across);
        // Where both meet is a corner without a use.
        if (control.Bar == null && !isDropped && bars is { Down: { } one, Across: { } other })
            Rect(At(one.Area.X), Down(other.Area.Y), Size(one.Area.Width), Size(other.Area.Height), FormColors.Face);
    }

    void ScrollBar(FormControl control, FormBarPlace bar)
    {
        var (x, y, wide, high) = (At(bar.Area.X), Down(bar.Area.Y), Size(bar.Area.Width), Size(bar.Area.Height));
        var ground = control.Bar != null ? FormColors.Of(control.BackColor) : FormColors.Face;
        Checkered(x, y, wide, high, ground, FormColors.White);
        var part = dialog is { Pressed: { Control: { } pressed } } && pressed == control ? dialog.Pressed.Part : FormPart.None;
        void End(FormArea area, bool isFirst)
        {
            var isDown = part == (bar.IsAcross ? isFirst ? FormPart.Left : FormPart.Right : isFirst ? FormPart.Up : FormPart.Down);
            var (left, top, across, along) = (At(area.X), Down(area.Y), At(area.Right) - At(area.X), Down(area.Bottom) - Down(area.Y));
            ButtonOf(control, left, top, across, along, isDown);
            var canGo = (control.IsEnabled || control.Rows != null) && (control.Bar != null || bar.Thumb > 0);
            Arrow(left + (isDown ? 1 : 0), top + (isDown ? 1 : 0), across, along, bar.IsAcross ? isFirst ? Direction.Left : Direction.Right : isFirst ? Direction.Up : Direction.Down,
                control.Bar != null ? FormColors.Of(control.ForeColor) : FormColors.Black, canGo);
        }

        End(bar.FirstButton, true);
        End(bar.LastButton, false);
        if (bar.Thumb <= 0 || !control.IsEnabled && control.Rows == null)
            return;
        var thumb = bar.ThumbArea;
        var (tx, ty, tw, th) = (At(thumb.X), Down(thumb.Y), At(thumb.Right) - At(thumb.X), Down(thumb.Bottom) - Down(thumb.Y));
        ButtonOf(control, tx, ty, tw, th, false);
        // The thumb of a bar with the keys shows its colors turned round (measured in the state it blinks in).
        if (control.Bar != null && control.HasFocus)
            Rect(tx + Size(2), ty + Size(2), tw - 2 * Size(2), th - 2 * Size(2), ~ground & 0xFFFFFF);
    }

    // ---------------------------------------------------------------- lists

    void ListBox(FormControl control)
    {
        Rect(left, top, width, height, FormColors.Of(control.BackColor));
        var list = FormSizes.ListOf(control);
        Rows(control, list, control.Rows!.Top, false);
        Bars(control, FormParts.BarsOf(control));
        Border(control, left, top, width, height);
    }

    /// <summary>The list of a combo box: a black line around, the rows as in a list box, the row under the mouse chosen.</summary>
    void Dropped(FormControl control)
    {
        Rect(0, 0, width, height, FormColors.Of(control.BackColor));
        Rows(control, FormSizes.ListOf(control), control.Rows!.Top, true);
        Bars(control, FormParts.BarsOf(control, true), true);
        Edge(0, 0, width, height, FormColors.Black, FormColors.Black, Math.Max(1, Size(1)));
    }

    /// <summary>
    /// The rows of a list from its first one shown, with the headings above and a black line below them. A row that is chosen is blue with white letters; the row with the keys has a
    /// dotted line. The text begins 9 pixels into a column.
    /// </summary>
    void Rows(FormControl control, FormArea list, int first, bool isDropped)
    {
        var rows = control.Rows!;
        var (font, row, signs, columns) = (Font(control), FormSizes.RowOf(control), FormSizes.SignsOf(control), FormSizes.ColumnsOf(control));
        // One that is off looks as others do (measured).
        var fore = FormColors.Of(control.ForeColor);
        var scroll = isDropped ? 0 : rows.ScrollX;
        const int begin = 9;
        void Cells(Func<int, string> text, int y, uint ink)
        {
            var x = signs - scroll;
            for (var c = 0; c < columns.Length && x < list.Width; c++)
            {
                if (columns[c] > 0 && x + columns[c] > 0)
                {
                    var (from, shown) = (x + (c == 0 ? begin : 7 + FormSizes.ColumnGap), text(c));
                    var room = columns[c] - (from - x);
                    if (shown.Length > 0 && room > 0)
                    {
                        var (at, wide) = (At(list.X + Math.Max(0, x)), Size(Math.Min(list.Width, x + columns[c])) - Size(Math.Max(0, x)));
                        var spare = Size(room) - font.Width(shown) - Size(3);
                        var place = At(list.X + from) + (control.TextAlign == 1 || spare < 0 ? 0 : control.TextAlign == 2 ? spare / 2 : spare);
                        Clipped(at, y, wide, font.Height, () => Text(control, shown, place, y, ink));
                    }
                }
                x += columns[c];
            }
        }

        if (rows.HasHeads)
        {
            var y = Down(list.Y - FormSizes.HeadsOf(control));
            Clipped(At(list.X), y, Size(list.Width), Down(list.Y) - y, () => Cells(c => c < rows.Heads.Length ? rows.Heads[c] : "", y, fore));
            Rect(At(list.X), Down(list.Y) - 1, Size(list.Width), 1, FormColors.Black);
            var edge = signs - scroll;
            for (var c = 0; c + 1 < columns.Length; c++)
            {
                edge += columns[c];
                if (edge > 0 && edge < list.Width)
                    Rect(At(list.X + edge), y, 1, Down(list.Y) - y, FormColors.Black);
            }
        }
        Clipped(At(list.X), Down(list.Y), Size(list.Width), Size(list.Height), () =>
        {
            for (var r = first; r < rows.Items.Count && (r - first) * row < list.Height; r++)
            {
                var (y, item) = (Down(list.Y + (r - first) * row), rows.Items[r]);
                var isChosen = isDropped ? dialog != null && r == dialog.DroppedRow : rows.IsSelected(r);
                if (signs > 0)
                    Sign(rows.MultiSelect == 0, true, isDropped ? r == rows.Index : isChosen, true, false, At(list.X + (rows.MultiSelect == 0 ? 3 : 2)), y + Size(2));
                // The ground begins behind the signs, where the text has its room.
                var from = signs > 0 ? At(list.X + signs) : At(list.X);
                var wide = At(list.X + list.Width) - from;
                if (isChosen)
                    Rect(from, y, wide, Size(row), FormColors.Chosen);
                Cells(c => rows.TextOf(item, c), y + (Size(row) - font.Height) / 2 * (signs > 0 ? 0 : 1), isChosen ? FormColors.White : fore);
                if (r == (isDropped ? dialog?.DroppedRow : rows.Index) && (isDropped || control.HasFocus))
                    Dotted(from, y, wide, Size(row), isChosen ? 0xFF872Bu : FormColors.Black, isChosen ? FormColors.Chosen : null);
            }
        });
    }
}
