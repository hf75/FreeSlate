using System.Buffers.Binary;
using System.Runtime.CompilerServices;
using FreeSlate.Equations;
using FreeSlate.Fonts;
using FreeSlate.Text;

namespace FreeSlate.Pdf;

/// <summary>What those glyphs of a font stand for that no character leads to: ligatures, other forms of letters and digits, the bigger signs
/// of formulas. The programs that write PDF files often leave it open, for example Word for the "ti" of Calibri.</summary>
static class GlyphOrigins
{
    static readonly ConditionalWeakTable<FontData,Dictionary<uint,string>> read = [];

    internal static Dictionary<uint,string> Of(FontData font) => read.GetValue(font,Read);

    static Dictionary<uint,string> Read(FontData font)
    {
        var encoded = PdfTrueType.ReverseMap(font);
        var names = encoded.ToDictionary(p => p.Key,p => char.ConvertFromUtf32(p.Value));
        if (font.Table("GSUB") is { } table)
            // What takes the place of a letter can itself be replaced by something else.
            for (int pass = 0, before = -1; pass < 3 && names.Count != before; pass++)
            {
                before = names.Count;
                Substitutions(table,names);
            }
        if (MathTable.Of(font) is { } math)
            foreach (var (glyph,name) in names.ToArray())
                foreach (var (variant,_) in math.Variants(glyph,vertically:true).Concat(math.Variants(glyph,vertically:false))) names.TryAdd(variant,name);
        foreach (uint glyph in encoded.Keys) names.Remove(glyph);
        // Fonts of signs like Wingdings have no characters but numbers, which programs write as U+F000 and the following.
        for (int code = 0x20; code < 0x100; code++)
            if (font.GlyphFor(0xf000 | code) is > 0 and var sign && !encoded.ContainsKey(sign)) names.TryAdd(sign,((char)(0xf000 | code)).ToString());
        return names;
    }

    // OpenType 1.9, GSUB. Lookups of the types 1 (one glyph for one), 3 (one of several for one) and 4 (one for several), also within type 7.
    static void Substitutions(byte[] table,Dictionary<uint,string> names)
    {
        int lookups = U16(8);
        for (int l = 0; l < U16(lookups); l++)
        {
            int lookup = lookups+U16(lookups+2+l*2);
            for (int t = 0; t < U16(lookup+4); t++)
            {
                int kind = U16(lookup), at = lookup+U16(lookup+6+t*2);
                if (kind == 7) (kind,at) = (U16(at+2),at+(U16(at+4) << 16 | U16(at+6)));
                if (kind is not (1 or 3 or 4)) continue;
                int form = U16(at);
                foreach (var (glyph,index) in Coverage(at+U16(at+2)))
                {
                    if (!names.TryGetValue(glyph,out var name)) continue;
                    if (kind == 1 && form == 1) names.TryAdd((uint)(glyph+U16(at+4) & 0xffff),name);
                    else if (kind == 1 && index < U16(at+4)) names.TryAdd((uint)U16(at+6+index*2),name);
                    else if (kind != 1 && index < U16(at+4))
                    {
                        int set = at+U16(at+6+index*2);
                        for (int i = 0; i < U16(set); i++)
                            if (kind == 3) names.TryAdd((uint)U16(set+2+i*2),name);
                            else
                            {
                                int ligature = set+U16(set+2+i*2), count = U16(ligature+2);
                                string whole = name;
                                int c = 1;
                                while (c < count && c < 9 && names.TryGetValue((uint)U16(ligature+2+c*2),out var next)) (whole,c) = (whole+next,c+1);
                                if (c == count) names.TryAdd((uint)U16(ligature),whole);
                            }
                    }
                }
            }
        }

        int U16(int at) => at >= 0 && at+2 <= table.Length ? BinaryPrimitives.ReadUInt16BigEndian(table.AsSpan(at)) : 0;

        IEnumerable<(uint Glyph,int Index)> Coverage(int at)
        {
            int count = U16(at+2);
            if (U16(at) == 1)
                for (int i = 0; i < count; i++) yield return ((uint)U16(at+4+i*2),i);
            else if (U16(at) == 2)
                for (int r = 0; r < count; r++)
                    for (int first = U16(at+4+r*6), last = U16(at+6+r*6), g = first; g <= last; g++) yield return ((uint)g,U16(at+8+r*6)+g-first);
        }
    }
}

sealed partial class PdfFont
{
    FontData? original;
    bool searched;
    readonly Dictionary<uint,string?> origins = [];

    // 9.10.3. A program that does not know a character writes U+0000. The font itself knows it, if it is installed: programs cut fonts down, but the
    // glyphs keep their numbers.
    string? Origin(uint glyph,double width)
    {
        if (!embedded || Type3 != null || glyph == 0 || face == null) return null;
        if (origins.TryGetValue(glyph,out var known)) return known;
        return origins[glyph] = Installed() is { } own ? Search(own) : null;

        string? Search(FontData font)
        {
            var names = GlyphOrigins.Of(font);
            double em = 1000d/font.UnitsPerEm;
            if (names.TryGetValue(glyph,out var name) && Same(font,glyph,face,glyph)) return name;
            // Another version of the font, or one that is as wide: a ligature of the same width, if there is only one.
            var alike = names.Where(n => n.Value.Length > 1 && !char.IsSurrogate(n.Value[0]) && Math.Abs(font.GlyphAdvance(n.Key)*em-width) < .8).Select(n => n.Value).Distinct().Take(2).ToArray();
            return alike.Length == 1 ? alike[0] : null;
        }
    }

    readonly Dictionary<uint,char?> numbers = [];

    /// <summary>The number of a glyph in a font of signs like Wingdings that is installed, U+F020 or one of the following. Such a font has no characters.</summary>
    internal char? Number(uint glyph)
    {
        if (Type3 != null || glyph == 0 || face == null) return null;
        if (numbers.TryGetValue(glyph,out var known)) return known;
        char? found = null;
        if (Installed() is { } font && font.GlyphFor(0xf041) is > 0 and var first && font.GlyphFor('A') == first)
        {
            var signs = Enumerable.Range(0xf020,0xe0).Select(c => (Code:(char)c,Glyph:font.GlyphFor(c))).Where(s => s.Glyph != 0 && Same(font,s.Glyph,face,glyph)).DistinctBy(s => s.Glyph).ToArray();
            // Programs cut fonts down, but the glyphs keep their numbers as a rule.
            found = signs.Where(s => s.Glyph == glyph || signs.Length == 1).Select(s => (char?)s.Code).FirstOrDefault();
        }
        return numbers[glyph] = found;
    }

    FontData? Installed()
    {
        if (searched) return original;
        searched = true;
        return original = FontResolver.Of(locator).TryResolveTypeface(Family,Bold,Slanted)?.Data ?? (MetricTwins.Of(Family).Count != 0 ? FontResolver.Of(locator).Resolve(Family,Bold,Slanted).Data : null);
    }

    // Whether two glyphs of different versions of a font are the same.
    static bool Same(FontData font,uint glyph,FontData other,uint sign)
    {
        double em = 1000d/font.UnitsPerEm, own = 1000d/other.UnitsPerEm;
        if (Math.Abs(font.GlyphAdvance(glyph)*em-other.GlyphAdvance(sign)*own) >= 1.5) return false;
        var (a,b) = (font.GlyphBox(glyph),other.GlyphBox(sign));
        return Math.Abs(a.Left*em-b.Left*own) < 2 && Math.Abs(a.Right*em-b.Right*own) < 2 && Math.Abs(a.Top*em-b.Top*own) < 2 && Math.Abs(a.Bottom*em-b.Bottom*own) < 2;
    }
}
