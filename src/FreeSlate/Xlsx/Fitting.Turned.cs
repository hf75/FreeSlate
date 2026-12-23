using System.Text;
using FreeSlate.Xlsx.Cells;

namespace FreeSlate.Xlsx;

/// <summary>
/// How texts are fitted that are turned in their cells and wrap (measured: tests/corpus/xlsx/questions/make/21-angles, and
/// 600 more columns and rows of other texts, widths and angles):
/// <list type="bullet">
/// <item>A row whose cell has a text turned upright finds the least length of lines for which the column has room for all
/// of them, breaking words where it must; a text with lines of its own is not broken further than its lines would be high
/// if it lay. A few of a hundred rows Excel makes some pixels higher than that.</item>
/// <item>A text turned by another angle takes what it needs lying in its column, its lines broken as usual, or what its
/// longest line needs turned, whichever is less: "Umsatz im ersten Quartal" at 45 degrees in a column of 80 pixels its
/// three lying lines.</item>
/// <item>Stacked letters find the least length of columns of letters for which there is room beside each other.</item>
/// <item>A column takes the lines or columns of letters the height of the row makes, each a line of the font wide; of
/// lines at an angle, a line's height by the sine apart, each its own length where they rise, the longest one's for all
/// where they fall.</item>
/// </list>
/// </summary>
sealed partial class Fitting
{
    /// <summary>The lines of a text that ends only where it says so itself.</summary>
    static List<TextLine> Paragraphs(in Content content) => Lines(content, 0);

    static int Longest(List<TextLine> lines) => lines.Max(l => l.Width);

    static int Total(in Content content, List<TextLine> lines) => content.Stacked(lines) is var (up, down) ? up + down : 0;

    /// <summary>What a text turned by an angle keeps from the row's edges.</summary>
    static int Slant(int digit, double sin) => 2 * Round(Side(digit) * sin) + 1;

    /// <summary>The height a row needs for a text that wraps and is turned in a column of so many pixels.</summary>
    int TurnedRow(in Content content, Look look, int column, int digit)
    {
        var line = content.Line.Above + content.Line.Below;
        var wide = sheet.OwnPixels(column);
        if (look.Angle == Stacked)
        {
            var letters = Letters(content);
            var most = Math.Max(TextLines.Break([letters], int.MaxValue).Count, (wide - Held(0, digit)) / line);
            return Least(1, Math.Max(1, letters.Text.Length), room => TextLines.Break([letters], room).Count <= most) * line + 2;
        }
        var own = Paragraphs(content);
        if (look.Angle == 90)
        {
            var (text, beside) = (content, wide - Margin(digit));
            var room = Least(Math.Max(1, Total(content, own) - Held(0, digit)), Longest(own), room =>
            {
                var lines = Lines(text, room);
                return lines.Count <= own.Count || Total(text, lines) <= beside;
            });
            return Held(Longest(Lines(content, room)), digit);
        }
        var (cos, sin) = Turned(look.Angle);
        return Math.Min(Round(Longest(own) * sin + line * cos) + Slant(digit, sin),
            Total(content, Lines(content, RoomOf(column, look.Format.Alignment, digit))));
    }

    /// <summary>The width a column needs for a text that wraps and is turned in a row as high as it is.</summary>
    int TurnedColumn(in Content content, Look look, int row, int digit)
    {
        var high = (int)Math.Round((sheet.Cells.Row(row) is { } own && !double.IsNaN(own.Height) ? own.Height * 4 / 3 : Row(row)) * zoom / 100, MidpointRounding.AwayFromZero);
        var (above, below) = Zoomed(content.Line);
        var line = above + below;
        if (look.Angle == Stacked)
            return TextLines.Break([Letters(content)], Math.Max(1, (high - 2) / line)).Count * line + Held(0, digit);
        if (look.Angle == 90)
        {
            // The longest lines a row as high as this would be fitted to.
            var room = Math.Max(1, high - Held(0, digit));
            while (room > 1 && Held(room, digit) > high)
                room--;
            var (up, down) = Zoomed(content.Stacked(Lines(content, room)));
            return up + down - 1 + Held(0, digit);
        }
        var (cos, sin) = Turned(look.Angle);
        var lines = Lines(content, Math.Max(1, (int)Math.Floor((high - Slant(digit, sin) - line * cos) / sin + 1e-9)));
        var (from, reach, longest) = (0.0, 0.0, Longest(lines));
        for (var k = 0; k < lines.Count; k++)
        {
            reach = Math.Max(reach, from + (look.Falls ? longest : lines[k].Width) * cos);
            from += line / sin;
        }
        return Held(Round(reach + line * sin), digit);
    }

    /// <summary>A text whose characters count one each, as they do stacked; those joined to the one before it nothing.</summary>
    static TextSpan Letters(in Content content)
    {
        var text = string.Concat(content.Spans.Select(s => s.Text));
        var ones = new int[text.Length];
        var at = 0;
        foreach (var rune in text.EnumerateRunes())
        {
            ones[at] = 1;
            at += rune.Utf16SequenceLength;
        }
        return new TextSpan(text, content.Spans[0].Widths, 0, ones);
    }

    /// <summary>The least number from one to another that will do, where all do that are greater than one which does; the last where none does.</summary>
    static int Least(int from, int to, Func<int, bool> does)
    {
        while (from < to)
        {
            var middle = from + (to - from) / 2;
            if (does(middle))
                to = middle;
            else
                from = middle + 1;
        }
        return from;
    }
}
