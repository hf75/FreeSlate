using FreeSlate.Text;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Vba.Dialogs;

/// <summary>
/// The font of a control as it is drawn: letters as wide as Windows gives them at 96 pixels per inch, lines as high as the font. Measured: MSForms lays its
/// texts out so, "Tahoma" of 8.25 points in lines of 13 pixels with 11 of them above the baseline.
/// </summary>
sealed class FormFont
{
    static readonly System.Runtime.CompilerServices.ConditionalWeakTable<BookFonts,
        System.Collections.Concurrent.ConcurrentDictionary<(string Name, int Pixels, bool Bold, bool Italic), FormFont>> known = [];

    readonly FontWidths widths;

    FormFont(BookFonts fonts, string name, int pixels, bool bold, bool italic)
    {
        (Name, Pixels, IsBold, IsItalic) = (name, pixels, bold, italic);
        widths = fonts.Measurer.Font(name, pixels * 0.75, bold, italic);
        Face = fonts.Font(name, 0, bold, italic);
        (Ascent, Descent, _) = PrintMetrics.Vertical(Face.Data, pixels);
    }

    internal string Name { get; }
    internal int Pixels { get; }
    internal bool IsBold { get; }
    internal bool IsItalic { get; }
    internal ResolvedFont Face { get; }
    internal int Ascent { get; }
    internal int Descent { get; }

    /// <summary>How far below the baseline a line under the text stands, and how thick it is: as the font says (measured: a pixel for "Tahoma" of 11, two for "Arial" of 16).</summary>
    internal int LineBelow => Math.Max(1, (int)Math.Round(Face.Data.UnderlinePosition * Pixels, MidpointRounding.AwayFromZero));

    internal int LineThickness => Math.Max(1, (int)Math.Round(Face.Data.UnderlineThickness * Pixels, MidpointRounding.AwayFromZero));

    /// <summary>The height of a line.</summary>
    internal int Height => Ascent + Descent;

    /// <summary>The font of a control, in its own pixels where a zoom enlarges what is laid out with it.</summary>
    /// <param name="control">The control.</param>
    /// <param name="zoom">How much larger it is drawn.</param>
    internal static FormFont Of(FormControl control, double zoom = 1)
    {
        var (font, fonts) = (control.Font, control.Site.Fonts);
        var pixels = Math.Clamp((int)Math.Round(font.Size * zoom * 96 / 72, MidpointRounding.AwayFromZero), 1, 2000);
        return known.GetValue(fonts, _ => new()).GetOrAdd((font.Name, pixels, font.IsBold, font.IsItalic), key => new FormFont(fonts, key.Name, key.Pixels, key.Bold, key.Italic));
    }

    internal int Width(ReadOnlySpan<char> text)
    {
        var width = 0;
        foreach (var rune in text.EnumerateRunes())
            width += rune.Value is '\t' ? 8 * widths.Width(' ') : rune.Value < ' ' ? 0 : widths.Width(rune.Value);
        return width;
    }

    /// <summary>
    /// The lines of a text in a room: each paragraph of its own, broken behind the last blank before the word that has no room, and within a word that is wider than the
    /// room. Blanks at the end of a line do not count.
    /// </summary>
    internal List<FormLine> Break(string text, int room)
    {
        var lines = new List<FormLine>();
        for (var start = 0; ;)
        {
            var end = text.AsSpan(start).IndexOfAny('\r', '\n');
            end = end < 0 ? text.Length : start + end;
            BreakParagraph(text, start, end, room, lines);
            if (end == text.Length)
                return lines;
            start = end + (text[end] == '\r' && end + 1 < text.Length && text[end + 1] == '\n' ? 2 : 1);
        }
    }

    void BreakParagraph(string text, int start, int end, int room, List<FormLine> lines)
    {
        if (room == int.MaxValue)
        {
            lines.Add(new FormLine(start, end - start));
            return;
        }
        while (true)
        {
            var (width, last, at) = (0, -1, start);
            while (at < end)
            {
                var next = at + (char.IsHighSurrogate(text[at]) && at + 1 < end ? 2 : 1);
                var step = Width(text.AsSpan(at, next - at));
                if (text[at] != ' ' && width + step > room && at > start)
                    break;
                width += step;
                if (text[at] is ' ' or '-')
                    last = next;
                at = next;
            }
            if (at >= end)
            {
                lines.Add(new FormLine(start, end - start));
                return;
            }
            var stop = last > start ? last : at;
            lines.Add(new FormLine(start, stop - start));
            start = stop;
        }
    }
}
