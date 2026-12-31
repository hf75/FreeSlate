using System.Globalization;
using System.Text;
using FreeSlate.Fonts;
using FreeSlate.Text;

namespace FreeSlate.Pdf;

sealed partial class PdfFont
{
    readonly Dictionary<int,(byte[] Code,Letter Letter)?> codes = [];
    bool? refuses;

    /// <summary>9.9.1. Whether the font that comes with the file says that nothing new must be written with it.</summary>
    internal bool Refuses => refuses ??= embedded && face != null && FontGrant.Read(face.Table("OS/2")) is { Editable:false };

    /// <summary>The code by which strings show a character with this font. None if the font has no letter for it, as most fonts that
    /// come with a file only have the letters they needed, or if readers would take the code for something else.</summary>
    internal (byte[] Code,Letter Letter)? Code(Rune character)
    {
        if (codes.TryGetValue(character.Value,out var known)) return known;
        return codes[character.Value] = Find();

        (byte[],Letter)? Find()
        {
            if (Refuses) return null;
            string text = character.ToString();
            bool space = Rune.IsWhiteSpace(character), accent = Rune.GetUnicodeCategory(character) is UnicodeCategory.NonSpacingMark or UnicodeCategory.EnclosingMark;
            foreach (var code in Candidates(character,text))
            {
                int end = 0;
                var letter = Next(code,ref end);
                if (end != code.Length || letter.Text != text) continue;
                if (Type3 != null ? letter.Procedure == null || Type3.Lookup(letter.Procedure) == null : !space && (letter.Id == 0 || letter.Path.Length == 0)) continue;
                // A font that has been cut down can still name its lost letters, but knows no width for them.
                if (accent || (Vertical ? letter.AdvanceY != 0 : letter.Width > 0)) return (code,letter);
            }
            return null;
        }
    }

    Dictionary<string,List<byte>>? single;

    IEnumerable<byte[]> Candidates(Rune character,string text)
    {
        if (Codes(character).TryGetValue(text,out var known)) yield return known;
        if (composite)
        {
            // 9.7.4.2. The codes of most fonts are the numbers of their letters.
            if (predefined == null && face?.HasGlyph(character.Value) == true && face.GlyphFor(character.Value) is > 0 and <= 65535 and var glyph) yield return [(byte)(glyph>>8),(byte)glyph];
            yield break;
        }
        // 9.10.2. What a code stands for can be told in many places.
        if (single == null)
        {
            single = [];
            for (int i = 0; i < 256; i++)
            {
                int end = 0;
                string said = Next([(byte)i],ref end).Text;
                if (said.Length == 0) continue;
                if (!single.TryGetValue(said,out var list)) single[said] = list = [];
                list.Add((byte)i);
            }
        }
        foreach (byte code in single.GetValueOrDefault(text) ?? []) yield return [code];
    }

    bool? bold, slanted;

    /// <summary>Whether its letters are bold. A font that has been cut down often tells it only in its own tables.</summary>
    internal bool Bold => bold ??= Characteristics is { FontWeight:>=600 } or { ForceBold:true } || embedded &&
        (Style is int style && (style & 1) != 0 || face?.Table("OS/2") is { Length:>=6 } table && (table[4] << 8 | table[5]) is >= 600 and <= 1000);

    internal bool Slanted => slanted ??= Characteristics.Italic || sloped || embedded && Style is int style && (style & 2) != 0;

    // OpenType 1.9, head: macStyle.
    int? Style => face?.Table("head") is { Length:>=46 } head ? head[44] << 8 | head[45] : null;

    string? called, substitute;

    /// <summary>The family of the font, as far as it can be told: a font in a PDF file has only a name of its own.</summary>
    internal string Family => called ??= locator.NamedFaces(Name).FirstOrDefault()?.Family ?? Standard() ?? (Characteristics.FontFamily is { Length:>0 } told && told != Name ? told : Stem());

    /// <summary>The family for letters that the font does not have: the same one if it is there, otherwise one of its kind.</summary>
    internal string Substitute
    {
        get
        {
            if (substitute != null) return substitute;
            var fonts = FontResolver.Of(locator);
            foreach (string family in new[] { Family,Stem() })
                if (fonts.TryResolveTypeface(family,false,false) != null || MetricTwins.Of(family).Count != 0) return substitute = family;
            return substitute = Even() ? "Courier New" : Characteristics.Serifed ? "Times New Roman" : "Arial";
        }
    }

    string Stem() => Standard() ?? OriginalFamily(Name.Split('-',',')[0]);

    // 9.6.2.2. What takes the place of the fonts that every program has.
    string? Standard() => Name.Split('-',',')[0] switch
    {
        "" or "Helvetica" or "ArialMT" => "Arial", "Times" or "TimesNewRomanPS" or "TimesNewRomanPSMT" => "Times New Roman",
        "Courier" or "CourierNewPS" or "CourierNewPSMT" => "Courier New", _ => null
    };

    // Many fonts that have only one width do not say so.
    bool Even()
    {
        if (!Characteristics.Proportional || Type3 != null) return !Characteristics.Proportional;
        var wide = widths.Values.Where(w => w > 0).Distinct().Take(2).ToArray();
        return wide.Length == 1 && widths.Count > 8;
    }
}
