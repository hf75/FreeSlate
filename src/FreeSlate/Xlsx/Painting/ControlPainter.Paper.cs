using System.Globalization;
using FreeSlate.Drawing;
using FreeSlate.Rendering;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// Form controls on paper, which Excel 16 draws otherwise than on the screen: every control but a spinner in the same flat
/// look, with thin lines, whatever its look on the screen is (measured in pages printed to PDF, where a control is a
/// picture of 200 pixels to the inch with its text over it; here it is drawn in lines). A button has round corners. The
/// signs of check boxes and option buttons are 13 pixels of the screen wide as there; a check box that is neither on nor
/// off is gray; the chosen entry of a list stands in a frame; the bars of lists have a trough and a raised thumb, a scroll
/// bar only a line across it where it stands, and is white where its arrows would be; the arrows of a spinner and of a
/// drop-down list are black. The frames of lists are lines of the printer's pixels, which their pictures show in gray.
/// </summary>
sealed partial class ControlPainter
{
    static readonly RgbColor Trough = Rgb(0xCBCBCB), Between = Rgb(0x808080), Rim = Rgb(0xADADAD), Faint = Rgb(0xAAAAAA);

    /// <summary>The items of a control on a page, whose edges lie at pixels of the printer.</summary>
    public static List<SceneItem> OnPaper(SheetDevice device, SheetControl control, double left, double top, double right, double bottom)
    {
        var painter = new ControlPainter(device, control, ControlPart.None, left, top, right, bottom);
        painter.Print();
        return painter.items;
    }

    /// <summary>A pixel of the pictures Excel prints, 200 to the inch, in the printer's.</summary>
    double Fine => 0.36 / pt;

    void Print()
    {
        if (right <= left || bottom <= top)
            return;
        switch (control.Kind)
        {
            case ControlKind.Button:
                PrintButton();
                break;
            case ControlKind.CheckBox or ControlKind.OptionButton:
                PrintCheck();
                break;
            case ControlKind.GroupBox:
                PrintGroup();
                break;
            case ControlKind.Label:
                Texts(x0);
                break;
            case ControlKind.EditBox:
                Rect(left, top, right - left, bottom - top, White);
                Outline(left, top, right, bottom, Fine, Black);
                Texts(x0);
                break;
            case ControlKind.Dialog:
                // Not measured, as Excel could not be had to print a dialog sheet: flat as the rest, without the dots.
                var bar = 16 * zoom;
                Rect(left, top, right - left, bottom - top, White);
                Rect(left, top, right - left, bar, TitleBar);
                Rect(left, top + bar, right - left, Fine, Black);
                Outline(left, top, right, bottom, Fine, Black);
                Texts(x0);
                break;
            case ControlKind.ListBox:
                PrintList();
                break;
            case ControlKind.DropDown:
                PrintDrop();
                break;
            case ControlKind.ScrollBar:
                PrintBar();
                break;
            case ControlKind.Spinner:
                var half = (bottom - top) / 2.0;
                Rect(left, top, right - left, bottom - top, control.ThreeD ? Face : White);
                // It alone is printed in the printer's own pixels, 600 to the inch.
                if (!control.ThreeD)
                    Outline(left, top, right, bottom, Fine / 3, Black);
                Rect(left, top + half - Fine / 2, right - left, control.ThreeD ? Fine : Fine / 3, control.ThreeD ? Rgb(0xD9D9D9) : Black);
                Arrow(left, top, right - left, half, up: true);
                Arrow(left, top + half, right - left, half, up: false);
                break;
        }
    }

    /// <summary>A frame inside the edges of a rectangle.</summary>
    void Outline(double x0, double y0, double x1, double y1, double width, RgbColor color)
    {
        Rect(x0, y0, x1 - x0, width, color);
        Rect(x0, y1 - width, x1 - x0, width, color);
        Rect(x0, y0 + width, width, y1 - y0 - 2 * width, color);
        Rect(x1 - width, y0 + width, width, y1 - y0 - 2 * width, color);
    }

    string At(double x, double y) => string.Create(CultureInfo.InvariantCulture, $"{x * pt:0.###} {y * pt:0.###}");

    void Path(string data, RgbColor? fill, RgbColor? stroke = null, double width = 0) => items.Add(new PathsItem([new PathItem(data, fill, stroke, width * pt)]));

    /// <summary>A circle in four curves (the control points of a quarter 0.5523 of the radius from its ends).</summary>
    string Circle(double x, double y, double radius)
    {
        var bend = radius * 0.5523;
        return $"M{At(x + radius, y)}C{At(x + radius, y + bend)} {At(x + bend, y + radius)} {At(x, y + radius)}C{At(x - bend, y + radius)} {At(x - radius, y + bend)} {At(x - radius, y)}"
            + $"C{At(x - radius, y - bend)} {At(x - bend, y - radius)} {At(x, y - radius)}C{At(x + bend, y - radius)} {At(x + radius, y - bend)} {At(x + radius, y)}Z";
    }

    /// <summary>An arrow's head in the middle of a room: a triangle on a foot a quarter of it high.</summary>
    void Arrow(double x, double y, double width, double height, bool up)
    {
        var (wide, high) = (Math.Min(width, height) * 0.51, Math.Min(width, height) * 0.33);
        var (middle, top) = (x + width / 2, y + (height - high) / 2 + (up ? 0 : 0.03 * height));
        var (tip, foot, shoulder) = up ? (top, top + high, top + 0.75 * high) : (top + high, top, top + 0.25 * high);
        Path($"M{At(middle - wide / 2, foot)}L{At(middle - wide / 2, shoulder)}L{At(middle, tip)}L{At(middle + wide / 2, shoulder)}L{At(middle + wide / 2, foot)}Z", Black);
    }

    void PrintButton()
    {
        // The line's middle, and the corners' radius of 6 pixels of the screen.
        var (inset, radius) = (Fine / 2, Math.Min(6 * zoom, Math.Min(right - left, bottom - top) / 2.0));
        var (x, y, across, down, bend) = (left + inset, top + inset, right - inset, bottom - inset, radius * (1 - 0.5523));
        Path($"M{At(x + radius, y)}L{At(across - radius, y)}C{At(across - bend, y)} {At(across, y + bend)} {At(across, y + radius)}L{At(across, down - radius)}C{At(across, down - bend)} {At(across - bend, down)} {At(across - radius, down)}"
            + $"L{At(x + radius, down)}C{At(x + bend, down)} {At(x, down - bend)} {At(x, down - radius)}L{At(x, y + radius)}C{At(x, y + bend)} {At(x + bend, y)} {At(x + radius, y)}Z", White, Rim, Fine);
        Texts(x0);
    }

    void PrintCheck()
    {
        Ground();
        var size = 13 * zoom;
        var (x, y) = (Turned(x0 + 5 * zoom, size), (y0 + y1 - size) / 2);
        if (control.Kind == ControlKind.CheckBox)
        {
            Rect(x, y, size, size, control.State == ControlState.Mixed ? Between : White);
            Outline(x, y, x + size, y + size, 1.2 * Fine, Black);
            if (control.State == ControlState.On)
                Path($"M{At(x + 0.31 * size, y + 0.56 * size)}L{At(x + 0.5 * size, y + 0.72 * size)}L{At(x + 0.72 * size, y + 0.32 * size)}", null, Black, 1.3 * Fine);
        }
        else
        {
            var (middle, center) = (x + size / 2, y + size / 2);
            Path(Circle(middle, center, (size - Fine) / 2), White, Black, 1.2 * Fine);
            if (control.State == ControlState.On)
                Path(Circle(middle, center, size * 0.28), Black);
        }
        Texts(turned ? x0 : x0 + 19 * zoom);
    }

    /// <summary>Where a part so wide begins that is laid out from a place on.</summary>
    double Turned(double x, double width) => turned ? x0 + x1 - x - width : x;

    void PrintGroup()
    {
        var width = 1.2 * zoom;
        var (from, to) = (x0, x0);
        if (Titles() is { Count: > 0 } title)
        {
            var (wide, drawn) = (title.Sum(r => r.Width), new List<SceneItem>());
            (from, to) = (x0 + 8 * zoom, Math.Min(x1, x0 + 19 * zoom + wide));
            (from, to) = (Turned(from, to - from), Turned(from, to - from) + to - from);
            var at = Turned(x0 + 13 * zoom, wide);
            foreach (var run in title)
            {
                run.Draw(0, run.Text.Length, at, y0 + 6.5 * zoom, drawn);
                at += run.Width;
            }
            items.AddRange(drawn);
        }
        // On a sheet from right to left the picture lies a little further right, and ends within its last line.
        var shift = turned ? 2 * Fine : 0;
        Rect(x0 + shift, y0, from - x0, width, Black);
        Rect(to + shift, y0, x1 - to - shift, width, Black);
        Rect(x0 + shift, y1 - width, x1 - x0 - shift, width, Black);
        Rect(x0 + shift, y0, width, y1 - y0, Black);
        Rect(x1 - (turned ? Fine : width), y0, turned ? Fine : width, y1 - y0, turned ? Faint : Black);
    }

    /// <summary>What the bars of lists and scroll bars have in the room of their arrows on a sheet from right to left: a frame of two lines around the whole, open to the trough.</summary>
    void Rooms(double x, double y, double width, double height)
    {
        Rect(x, y, width, height, White);
        Outline(x, y, x + width, y + height, 2 * Fine, Dark);
        Outline(x + 2 * Fine, y + 2 * Fine, x + width - 2 * Fine, y + height - 2 * Fine, 1.5 * Fine, Shadow);
    }

    void PrintList()
    {
        var entries = control.Items;
        var chosen = control.SelectedEntries.ToHashSet();
        var first = control.FirstEntry - 1;
        var shown = control.Kept.Lines((y1 - y0) / zoom);
        var (pitch, bar) = ((y1 - y0) / shown, x1 - Math.Min(22 * zoom, x1 - x0));
        var field = Turned(x0, bar - x0);
        Rect(x0, y0, x1 - x0, y1 - y0, White);
        // Beside the bar the list has no frame.
        Rect(Turned(x0, Fine), y0, Fine, y1 - y0, Faint);
        Rect(field, y0, bar - x0, Fine, Rgb(0x565656));
        Rect(field, y1 - Fine, bar - x0, Fine, Rgb(0x565656));
        var drawn = new List<SceneItem>();
        for (var i = 0; i < shown && first + i < entries.Count; i++)
        {
            var y = y0 + i * pitch;
            var laid = new List<SceneItem>();
            Entry(entries[first + i], x0 + (turned ? 4.4 : 5) * zoom, y, pitch, null, laid);
            if (chosen.Contains(first + i + 1))
            {
                // The frame leaves out the text's place.
                var (thick, end) = (3 * Fine, x0 + 5 * zoom + (laid is [TextItem text, ..] ? text.Width / pt : 0));
                foreach (var (x, top, width, height) in new[] { (x0, y, thick, pitch), (bar - thick, y, thick, pitch), (x0, y, 4 * zoom, thick), (x0, y + pitch - thick, 4 * zoom, thick), (end, y, bar - end, thick), (end, y + pitch - thick, bar - end, thick) })
                    drawn.Add(new RectItem(Turned(x, Math.Max(0, width)) * pt, top * pt, Math.Max(0, width) * pt, height * pt, Black));
            }
            drawn.AddRange(laid);
        }
        items.Add(new ClipItem(field * pt, y0 * pt, (bar - x0) * pt, (y1 - y0) * pt, drawn));
        var arrow = Math.Min(x1 - bar, (y1 - y0) / 2);
        // The bar, from where to where: at the left edge where the control is turned.
        var (from, wide, to) = (Turned(bar, x1 - bar), x1 - bar, Turned(bar, x1 - bar) + x1 - bar);
        if (turned)
            Rooms(from, y0, wide, y1 - y0);
        else
            Rect(from, y0, wide, y1 - y0, Face);
        if (entries.Count <= shown)
        {
            // Without a thumb the bar is empty between the room of its arrows.
            Rect(from, y0 + arrow, wide, y1 - y0 - 2 * arrow, White);
            Rect(to - Fine, y0 + arrow, Fine, y1 - y0 - 2 * arrow, Rim);
            return;
        }
        var room = y1 - y0 - 2 * arrow;
        var length = room * shown / entries.Count;
        var at = y0 + arrow + (room - length) * first / (entries.Count - shown);
        Rect(from, y0 + arrow, wide, room, Trough);
        Rect(from, at, wide, length, Face);
        var (edge, line) = turned ? (3 * Fine, Shadow) : (Fine, Between);
        Rect(from, at + length - edge, wide, edge, line);
        Rect(to - edge, at, edge, length, line);
    }

    void PrintDrop()
    {
        Rect(x0, y0, x1 - x0, y1 - y0, White);
        Outline(x0, y0, x1, y1, Fine, Faint);
        var button = Math.Max(x0 + Fine, x1 - (y1 - y0));
        var entries = control.Items;
        if (control.Value is > 0 and var chosen && chosen <= entries.Count)
        {
            var drawn = new List<SceneItem>();
            Entry(entries[chosen - 1], x0 + (turned ? 4.4 : 5) * zoom, y0 + zoom, y1 - y0, null, drawn);
            items.Add(new ClipItem(Turned(x0, button - x0) * pt, y0 * pt, (button - x0) * pt, (y1 - y0) * pt, drawn));
        }
        Rect(Turned(button, x1 - Fine - button), y0 + Fine, x1 - Fine - button, y1 - y0 - 2 * Fine, Face);
        if (turned)
            Rect(x0 + x1 - button - Fine, y0, 3 * Fine, y1 - y0, Shadow);
        Arrow(Turned(button, x1 - button), y0, x1 - button, y1 - y0, up: false);
    }

    /// <summary>A bar between the squares its arrows would have, a raised line across it where it stands.</summary>
    void PrintBar()
    {
        var (least, most) = (control.Minimum, control.Maximum);
        var share = most > least ? (double)(control.Value - least) / (most - least) : 0;
        if (turned)
            Rooms(x0, y0, x1 - x0, y1 - y0);
        else
            Rect(x0, y0, x1 - x0, y1 - y0, White);
        // The light and the dark line where it stands.
        var (light, dark, line) = turned ? (1, 3, Shadow) : (2, 1, Between);
        if (control.Horizontal)
        {
            // It alone runs the other way on a sheet from right to left, which it does not on the screen.
            share = turned ? 1 - share : share;
            var arrow = Math.Min(y1 - y0, (x1 - x0) / 2);
            var (start, room) = (x0 + arrow, x1 - x0 - 2 * arrow);
            if (room <= 0)
                return;
            Rect(start, y0, room, y1 - y0, Trough);
            Rect(start, y0, room, Fine, Rim);
            Rect(start, y1 - Fine, room, Fine, Rim);
            var at = start + (room - 3 * Fine) * share;
            Rect(at, y0, light * Fine, y1 - y0, White);
            Rect(at + light * Fine, y0, dark * Fine, y1 - y0, line);
        }
        else
        {
            var arrow = Math.Min(x1 - x0, (y1 - y0) / 2);
            var (start, room) = (y0 + arrow, y1 - y0 - 2 * arrow);
            if (room <= 0)
                return;
            Rect(x0, start, x1 - x0, room, Trough);
            Rect(x0, start, Fine, room, Rim);
            Rect(x1 - Fine, start, Fine, room, Rim);
            var at = start + (room - 3 * Fine) * share;
            Rect(x0, at, x1 - x0, light * Fine, White);
            Rect(x0, at + light * Fine, x1 - x0, dark * Fine, line);
        }
    }
}
