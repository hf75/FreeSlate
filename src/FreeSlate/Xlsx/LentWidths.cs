using System.Text;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

/// <summary>
/// The widths of a font with the signs other fonts lend it. A number whose format writes 年 or 원 is as wide as it is drawn, whether the
/// cell's font has these signs or not: where it does not fit it shows # signs (measured with six fonts and signs of Japan, China and Korea).
/// </summary>
sealed class LentWidths : FontWidths
{
    readonly FontWidths own;
    readonly Dictionary<int, FontWidths> lent = [];

    LentWidths(FontWidths own) => this.own = own;

    public override int Width(int character) => lent.TryGetValue(character, out var other) ? other.Width(character) : own.Width(character);

    public override int Overhang => own.Overhang;

    public override int Ascent => own.Ascent;

    public override bool Slanted => own.Slanted;

    /// <summary>The widths a text in a cell's font is measured with at a zoom: the font's own where it has all the signs.</summary>
    public static FontWidths Of(string text, FontWidths own, CellFont font, double zoom, Workbook book)
    {
        if (MissingGlyphs.None(text) || MissingGlyphs.Pieces(text, book.Styles.Face(font).Data, font.Bold, font.Italic, book.Faces) is not { } pieces)
            return own;
        var widths = new LentWidths(own);
        foreach (var (start, length, family) in pieces)
        {
            if (family == null)
                continue;
            var other = book.TextMeasurer.Shown(family, font.Size, font.Bold, font.Italic, zoom, font.Family);
            foreach (var rune in text.AsSpan(start, length).EnumerateRunes())
                widths.lent[rune.Value] = other;
        }
        return widths;
    }
}
