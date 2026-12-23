using FreeSlate.Rendering;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// Phonetic guides over the characters they belong to, where the workbook shows them (<see cref="Workbook.DrawsPhonetics"/>).
/// The Excel this engine was measured with shows none, so all of this follows the words of ECMA-376 (Part 1, 18.4.3, 18.4.6
/// and 18.18.56), and what they leave open is decided here: a line of the guides' font lies over each line of the text, a
/// guide stands on the line its first character is on, and none begins before the one left of it ends.
/// </summary>
abstract partial class SheetPainter
{
    /// <summary>A cell's guides, their font, and how high a line of it is and how much of that lies below its baseline.</summary>
    protected sealed record Guides(PhoneticGuide Guide, CellFont Font, int Height, int Below);

    /// <summary>A character of a line: its place in the whole text, where it begins and how wide it is.</summary>
    readonly record struct Character(int At, double X, int Width);

    /// <summary>The guides a cell shows over a text; null for one that shows none, for a text of a formula or one shown otherwise than it was entered.</summary>
    Guides? GuidesOf(int row, int column, string text)
    {
        if (!sheet.Workbook.DrawsPhonetics || !sheet.ShowsPhonetic(row, column) || sheet.RichText(row, column) is not { } own || own.Text != text
            || PhoneticGuide.Of(own, styles.Fonts) is not { } guide)
            return null;
        var font = guide.Font ?? (styles.Fonts.Count > 0 ? styles.Fonts[0] : styles.DefaultFont);
        var line = device.LineOf([font]);
        return new Guides(guide, font, line.Height, line.Below);
    }

    /// <summary>The characters of a text that stands on one line from a point on; the line feeds in it are not shown (<paramref name="text"/> has them).</summary>
    static List<Character> Characters(List<Laid> laid, string text, double x)
    {
        var line = new List<Character>();
        var at = 0;
        foreach (var piece in laid)
        {
            var widths = piece.WidthsOf(0, piece.Run.Text.Length);
            foreach (var width in widths)
            {
                while (at < text.Length && text[at] is '\n' or '\r')
                    at++;
                line.Add(new Character(at++, x, width));
                x += width;
            }
            x += piece.Lean;
        }
        return line;
    }

    /// <summary>The characters of a line of a text that wraps, as <see cref="Draw(TextLine, List{Laid}, Reading, double, int, double, bool, bool, double, List{SceneItem})"/> places them.</summary>
    static List<Character> Characters(TextLine line, List<Laid> laid, double x, int width, double room, bool stretch)
    {
        var characters = new List<Character>();
        var extra = stretch ? Math.Max(0, (int)room - width) : 0;
        var shares = line.Spaces + (width > line.Width ? 1 : 0);
        var spaces = 0;
        foreach (var piece in line.Pieces)
        {
            var before = laid.Take(piece.Run).Sum(l => l.Run.Text.Length);
            var widths = laid[piece.Run].WidthsOf(piece.Start, piece.Length);
            var offset = x + piece.X;
            for (var k = 0; k < widths.Length; k++)
            {
                characters.Add(new Character(before + piece.Start + k, offset + Share(spaces, shares, extra), widths[k]));
                offset += widths[k];
                spaces += laid[piece.Run].Run.Text[piece.Start + k] == ' ' ? 1 : 0;
            }
        }
        return characters;
    }

    /// <summary>Draws the guides of a line's characters on a baseline over them.</summary>
    void Over(Guides guides, List<Character> line, double baseline, List<SceneItem> drawn)
    {
        if (line.Count == 0)
            return;
        var free = line[0].X;
        double Drawn(string text, double x)
        {
            var laid = LayAll([new RichTextRun(text, guides.Font)]);
            Draw(laid, Reading.Simple, x, baseline, null, drawn);
            return x + laid.Sum(l => l.Width);
        }
        foreach (var run in guides.Guide.Runs)
        {
            var first = line.FindIndex(c => c.At == run.Start);
            if (first < 0)
                continue;
            var last = first;
            while (last + 1 < line.Count && line[last + 1].At < run.Start + run.Length)
                last++;
            var text = guides.Guide.Shown(run.Text);
            var (left, wide) = (line[first].X, line[last].X + line[last].Width - line[first].X);
            var own = LayAll([new RichTextRun(text, guides.Font)]).Sum(l => l.Width);
            if (guides.Guide.Alignment == PhoneticAlignment.Distributed && own < wide && text.Length > 1)
            {
                // Each letter in the middle of its share of the width.
                for (var k = 0; k < text.Length; k++)
                {
                    var letter = LayAll([new RichTextRun(text[k..(k + 1)], guides.Font)]).Sum(l => l.Width);
                    free = Drawn(text[k..(k + 1)], left + Math.Floor((wide * (2 * k + 1) / text.Length - letter) / 2));
                }
                continue;
            }
            free = Drawn(text, guides.Guide.Alignment switch
            {
                PhoneticAlignment.NoControl => free,
                PhoneticAlignment.Left => Math.Max(free, left),
                _ => Math.Max(free, left + Math.Floor((wide - own) / 2)),
            });
        }
    }
}
