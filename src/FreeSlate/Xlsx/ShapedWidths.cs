using System.Runtime.CompilerServices;
using FreeSlate.Text;

namespace FreeSlate.Xlsx;

/// <summary>
/// The widths of characters that join or combine: each letter's form in its word, a ligature's on its first character,
/// marks none, in whole pixels as those of all others are.
/// </summary>
static class ShapedWidths
{
    /// <summary>What the fonts' glyphs of joined letters are as characters of their own, which fonts' widths are known by.</summary>
    static readonly ConditionalWeakTable<FontData, Dictionary<uint, char>> forms = [];

    /// <summary>The features of a font a cell's text goes without: Windows sets its characters one by one.</summary>
    static readonly string[] Plain = ["-kern", "-liga", "-clig", "-calt", "-dlig", "-hlig"], Kerned = Plain[1..];

    /// <summary>The width of each character of a text; null for a text whose characters stand one after the other.</summary>
    public static int[]? Of(string text, FontData font, FontWidths widths, int pixels)
    {
        if (!ReadingOrder.Shapes(text))
            return null;
        var own = forms.GetValue(font, Forms);
        var result = new int[text.Length];
        // From one change of direction to the next, as the letters of each go one way.
        var levels = ReadingOrder.Levels(text, false);
        for (var from = 0; from < text.Length;)
        {
            var to = from + 1;
            while (to < text.Length && levels[to] % 2 == levels[from] % 2)
                to++;
            var piece = text[from..to];
            var back = levels[from] % 2 == 1;
            var set = font.GlyphsWithFeatures(piece, Plain, back);
            // Letters from right to left move together where their font kerns them (Calibri's do), those from left to right never.
            var kerned = back ? font.GlyphsWithFeatures(piece, Kerned, true) : set;
            for (var k = 0; k < set.Length; k++)
            {
                var glyph = set[k];
                if (glyph.Advance == 0 || glyph.Cluster >= piece.Length)
                    continue;
                var c = piece[glyph.Cluster];
                result[from + glyph.Cluster] += widths is SmallFontWidths || c >= '\u0590' && !own.ContainsKey(glyph.Id) ? (int)Math.Floor(glyph.Advance * pixels + 0.5)
                    : widths.Width(c < '\u0590' ? c : own[glyph.Id]);
                if (back && kerned.Length == set.Length)
                    result[from + glyph.Cluster] += (int)Math.Floor((kerned[k].Advance - glyph.Advance) * pixels + 0.5);
            }
            from = to;
        }
        return result;
    }

    static Dictionary<uint, char> Forms(FontData font)
    {
        var found = new Dictionary<uint, char>();
        foreach (var (from, to) in ((char, char)[])[('\u0590', '\u06FF'), ('\uFB1D', '\uFDFF'), ('\uFE70', '\uFEFC')])
        {
            for (var c = from; c <= to; c++)
            {
                if (font.GlyphFor(c) is var glyph and not 0)
                    found.TryAdd(glyph, c);
            }
        }
        return found;
    }
}
