using System.Globalization;
using System.Text;
using FreeSlate.Docx.Layout;
using FreeSlate.Text;

namespace FreeSlate.Xlsx;

/// <summary>
/// The fonts Excel draws characters in that a cell's font lacks. They are named in what it prints (measured with 85 groups of
/// characters in ten fonts, regular, bold and slanted), and its window shows the same: Japanese in MS Gothic, or in MS Mincho
/// beside a font with serifs or with characters all of one width, Korean in Malgun Gothic or Batang, Chinese characters those
/// lack in Microsoft JhengHei or PMingLiU, Thai in Tahoma, signs of mathematics in Cambria Math. A family without the
/// characters in the style asked for is passed over: slanted Arabic, which Arial's italic lacks, stands in Tahoma. The row
/// does not grow for them.
/// </summary>
static class MissingGlyphs
{
    /// <summary>The first character a font may lack; those before it, the Latin letters of Europe, all fonts of cells have.</summary>
    const char First = '\u0180';

    /// <summary>Whether a text has no character a font may lack.</summary>
    public static bool None(ReadOnlySpan<char> text) => !text.ContainsAnyInRange(First, '\uFFFF');

    /// <summary>
    /// A text cut into pieces by the fonts that have their characters, each with the family of its font, null for the
    /// cell's own; null for a text whose font has them all. Spaces stay in the cell's font, marks and what joins to a
    /// character in that character's.
    /// </summary>
    public static List<(int Start, int Length, string? Family)>? Pieces(string text, FontData font, bool bold, bool italic, BookFonts fonts)
    {
        if (None(text))
            return null;
        var pieces = new List<(int Start, int Length, string? Family)>();
        var (missing, joined) = (false, false);
        for (var at = 0; at < text.Length;)
        {
            if (Rune.DecodeFromUtf16(text.AsSpan(at), out var rune, out var length) != System.Buffers.OperationStatus.Done)
                (rune, length) = (Rune.ReplacementChar, 1);
            var c = rune.Value;
            var family = pieces.Count > 0 && (joined || Joins(rune)) ? pieces[^1].Family
                : c < First || Rune.IsWhiteSpace(rune) || Rune.GetUnicodeCategory(rune) is UnicodeCategory.Format or UnicodeCategory.Control or UnicodeCategory.PrivateUse ? null
                : at + length < text.Length && text[at + length] == '\uFE0F' ? Family(c, font, bold, italic, fonts, emoji: true)
                : font.HasGlyph(c) ? null : Family(c, font, bold, italic, fonts);
            joined = c == 0x200D;
            missing |= family != null;
            if (pieces.Count > 0 && pieces[^1].Family == family)
                pieces[^1] = pieces[^1] with { Length = pieces[^1].Length + length };
            else
                pieces.Add((at, length, family));
            at += length;
        }
        return missing ? pieces : null;
    }

    /// <summary>Whether a character belongs to the one before it: a mark, a joiner, the choice of a form or the colour of an emoji's skin.</summary>
    static bool Joins(Rune rune) => rune.Value is 0x200D or (>= 0xFE00 and <= 0xFE0F) or (>= 0x1F3FB and <= 0x1F3FF)
        || Rune.GetUnicodeCategory(rune) is UnicodeCategory.NonSpacingMark or UnicodeCategory.EnclosingMark or UnicodeCategory.SpacingCombiningMark;

    /// <summary>The first family that has a character in a style, null where none has: the cell's font then shows what it has for it.</summary>
    static string? Family(int c, FontData font, bool bold, bool italic, BookFonts fonts, bool emoji = false)
    {
        foreach (var family in emoji ? Emoji : Families(c, font))
        {
            if (fonts.Resolver.TryResolveFamily(family, bold, italic) is { } found && found.Data.HasGlyph(c))
                return family;
        }
        return null;
    }

    static readonly string[] Emoji = ["Segoe UI Emoji", "Segoe UI Symbol", "Noto Color Emoji"];

    /// <summary>The families for a character beside a font, in the order Excel takes them; after them others a machine without those may have.</summary>
    static IEnumerable<string> Families(int c, FontData font)
    {
        var (serif, wide) = (font.Serif && !font.FixedPitch, font.FixedPitch);
        // The fonts most like the cell's: they have more letters and signs than it may.
        string[] like = wide ? ["Courier New", "Arial"] : serif ? ["Times New Roman", "Cambria"] : ["Arial", "Calibri"];
        var japanese = serif || wide ? "MS Mincho" : "MS Gothic";
        if (c is >= 0x1F000 and <= 0x1FAFF || RunStyles.EmojiPresentation(c))
            return Emoji;
        return c switch
        {
            >= 0x0590 and <= 0x06FF or >= 0x0750 and <= 0x077F or >= 0x08A0 and <= 0x08FF or >= 0xFB1D and <= 0xFDFF or >= 0xFE70 and <= 0xFEFC
                => [like[0], "Tahoma", "Segoe UI", "Arial", "Noto Sans Hebrew", "Noto Sans Arabic"],
            >= 0x0530 and <= 0x058F or >= 0x10A0 and <= 0x10FF or >= 0xFB13 and <= 0xFB17 => ["Sylfaen", "Segoe UI", "Noto Sans Armenian", "Noto Sans Georgian"],
            >= 0x0700 and <= 0x074F => ["Segoe UI Historic", "Noto Sans Syriac"],
            >= 0x0780 and <= 0x07BF => ["MV Boli", "Noto Sans Thaana"],
            >= 0x0900 and <= 0x0DFF => ["Nirmala UI", "Mangal", "Noto Sans Devanagari"],
            >= 0x0E00 and <= 0x0E7F => ["Tahoma", "Leelawadee UI", "Noto Sans Thai"],
            >= 0x0E80 and <= 0x0EFF or >= 0x1780 and <= 0x17FF => ["Leelawadee UI", "Noto Sans Lao", "Noto Sans Khmer"],
            >= 0x0F00 and <= 0x0FFF => ["Microsoft Himalaya", "Noto Serif Tibetan"],
            >= 0x1000 and <= 0x109F => ["Myanmar Text", "Noto Sans Myanmar"],
            >= 0x1100 and <= 0x11FF or >= 0x3130 and <= 0x318F or >= 0xA960 and <= 0xA97F or >= 0xAC00 and <= 0xD7FF
                => [serif ? "Batang" : "Malgun Gothic", "Malgun Gothic", serif ? "Noto Serif CJK KR" : "Noto Sans CJK KR"],
            >= 0x1200 and <= 0x139F or >= 0x07C0 and <= 0x07FF or >= 0x2D30 and <= 0x2DDF => ["Ebrima", "Noto Sans Ethiopic"],
            >= 0x13A0 and <= 0x167F or >= 0xAB70 and <= 0xABBF => ["Gadugi", "Noto Sans Cherokee"],
            >= 0x1800 and <= 0x18AF => ["Mongolian Baiti", "Noto Sans Mongolian"],
            >= 0x2160 and <= 0x2188 => [japanese, .. like, "Cambria Math"],
            >= 0x2190 and <= 0x21FF or >= 0x2580 and <= 0x25FF => [like[0], "Cambria Math", "Segoe UI Symbol", "Noto Sans Symbols 2", "DejaVu Sans"],
            >= 0x2500 and <= 0x257F => [japanese, like[0], "DejaVu Sans"],
            >= 0x2010 and <= 0x2011 or >= 0x2070 and <= 0x209F or >= 0x2100 and <= 0x24FF or >= 0x27C0 and <= 0x27EF or >= 0x2980 and <= 0x2AFF or >= 0x1D400 and <= 0x1D7FF
                => ["Cambria Math", "Segoe UI Symbol", japanese, "STIX Two Math", "DejaVu Sans"],
            >= 0x2600 and <= 0x2BFF => ["Segoe UI Symbol", "Noto Sans Symbols", "Noto Sans Symbols 2", "DejaVu Sans"],
            >= 0x2E80 and <= 0xA4CF or >= 0xF900 and <= 0xFAFF or >= 0xFE30 and <= 0xFE4F or >= 0xFF00 and <= 0xFFEF or >= 0x20000 and <= 0x3FFFF
                => [japanese, serif ? "PMingLiU" : "Microsoft JhengHei", serif ? "PMingLiU-ExtB" : "MingLiU-ExtB", "Microsoft YaHei", "SimSun", serif ? "Noto Serif CJK JP" : "Noto Sans CJK JP"],
            _ => [.. like, "Segoe UI", "Segoe UI Symbol", "DejaVu Sans"],
        };
    }
}
