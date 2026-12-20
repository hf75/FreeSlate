using FreeSlate.Text;

namespace FreeSlate.Pdf;

// Annex D.4 and D.5. A glyph name can designate a shape that has no
// portable Unicode equivalent. Never replace the extraction string, or
// choose a glyph from this table for a font program supplied by the PDF.
sealed partial class PdfFont
{
    readonly record struct Variant(FontData Font, uint Glyph, string Path, double Advance);
    readonly Dictionary<string, Variant?> variants = [];

    Variant? NamedVariant(string name)
    {
        if (variants.TryGetValue(name, out var saved)) return saved;
        // Only the two finite repertoires have variants here. Differences
        // can move any of these names to a different character code.
        int slot = Array.IndexOf(PdfFontTables.Symbol, name);
        if (slot >= 0) return variants[name] = SymbolPart(name, slot);
        if (Array.IndexOf(PdfFontTables.MacExpert, name) < 0) return null;
        return variants[name] = ExpertPart(name);
    }

    static Variant Original(FontData font, uint glyph) =>
        new(font, glyph, font.Outline(glyph), font.GlyphAdvance(glyph));

    Variant? SymbolPart(string name, int slot)
    {
        // A Windows Symbol cmap uses the original code with an F0 high
        // byte. The font has distinct serif and sans copyright symbols.
        if (ReplacementFamily("Symbol") is { } symbol)
        {
            uint gid = symbol.GlyphFor(0xf000 + slot);
            if (gid != 0 && (slot == 32 || symbol.Outline(gid).Length > 0)) return Original(symbol, gid);
        }
        int scalar = name switch
        {
            "radicalex" => 0x203e, // overline
            "arrowvertex" => 0x23d0, "arrowhorizex" => 0x23af,
            "registerserif" or "registersans" => 0x00ae,
            "copyrightserif" or "copyrightsans" => 0x00a9,
            "trademarkserif" or "trademarksans" => 0x2122,
            "parenlefttp" => 0x239b, "parenleftex" => 0x239c, "parenleftbt" => 0x239d,
            "parenrighttp" => 0x239e, "parenrightex" => 0x239f, "parenrightbt" => 0x23a0,
            "bracketlefttp" => 0x23a1, "bracketleftex" => 0x23a2, "bracketleftbt" => 0x23a3,
            "bracketrighttp" => 0x23a4, "bracketrightex" => 0x23a5, "bracketrightbt" => 0x23a6,
            "bracelefttp" => 0x23a7, "braceleftmid" => 0x23a8, "braceleftbt" => 0x23a9,
            "braceex" => 0x23aa, "bracerighttp" => 0x23ab, "bracerightmid" => 0x23ac,
            "bracerightbt" => 0x23ad, "integralex" => 0x23ae,
            _ => 0
        };
        if (scalar == 0) return null;
        FontData? font = name.EndsWith("serif", StringComparison.Ordinal)
            ? ReplacementFamily("Times New Roman") ?? ReplacementFamily("Liberation Serif")
            : name.EndsWith("sans", StringComparison.Ordinal) ? ReplacementFamily("Arial") : null;
        if (font == null || font.GlyphFor(scalar) == 0) font = SubstituteGlyph(scalar);
        return font == null ? null : Original(font, font.GlyphFor(scalar));
    }

    Variant? ExpertPart(string name)
    {
        string stem, feature;
        double scaleX = 1, scaleY = 1, down = 0;
        if (name.EndsWith("small", StringComparison.Ordinal))
        {
            stem = name[..^5];
            feature = "c2sc";
            scaleX = scaleY = .78;
        }
        else if (name.EndsWith("oldstyle", StringComparison.Ordinal))
        {
            stem = name[..^8];
            feature = "onum";
            if (stem is "zero" or "one" or "two") scaleY = .76;
            if (stem is "three" or "four" or "five" or "seven" or "nine") down = .16;
        }
        else if (name.EndsWith("superior", StringComparison.Ordinal) ||
                 name.EndsWith("inferior", StringComparison.Ordinal))
        {
            stem = name[..^8];
            bool superior = name.EndsWith("superior", StringComparison.Ordinal);
            feature = superior ? "sups" : "subs";
            scaleX = scaleY = .62;
            down = superior ? -.34 : .14;
        }
        else if (name == "onefitted") (stem, feature) = ("one", "pnum");
        else if (name == "threequartersemdash") (stem, feature, scaleX) = ("emdash", "", .75);
        else if (name == "rupiah" && face != null)
        {
            uint r = face.GlyphFor('R'), p = face.GlyphFor('p');
            if (r == 0 || p == 0) return null;
            var right = Interpreter.MapOutline(face.Outline(p), new(1,0,0,1,face.GlyphAdvance(r),0));
            return new(face, r, face.Outline(r) + right, face.GlyphAdvance(r) + face.GlyphAdvance(p));
        }
        else return null;

        string text = PdfFontTables.Unicode(stem);
        if (text.Length != 1 || text[0] is >= '\ue000' and <= '\uf8ff')
            text = PdfFontTables.Unicode(stem.ToLowerInvariant());
        if (text.Length != 1) return null;
        var font = face;
        if (font == null || font.GlyphFor(text[0]) == 0) font = SubstituteGlyph(text[0]);
        if (font == null) return null;
        uint glyph = font.GlyphFor(text[0]);
        if (feature.Length > 0)
        {
            if (Alternate(text, feature) is { } id) return Original(font, id);
            if (feature == "c2sc" && char.IsUpper(text[0]) && Alternate(text.ToLowerInvariant(), "smcp") is { } sc)
                return Original(font, sc);
            if (feature == "subs" && Alternate(text, "sinf") is { } sub) return Original(font, sub);
        }
        // Optical fallback for a substitute without this OpenType feature.
        // Coordinates in a FontData outline point down. PDF advances from
        // Widths or the standard metrics take priority over this estimate.
        string path = font.Outline(glyph);
        if (scaleX != 1 || scaleY != 1 || down != 0)
            path = Interpreter.MapOutline(path, new(scaleX,0,0,scaleY,0,down * font.UnitsPerEm));
        return new(font, glyph, path, font.GlyphAdvance(glyph) * scaleX);

        uint? Alternate(string source, string tag)
        {
            var shaped = font.GlyphsWithFeatures(source, [tag]);
            return shaped is [{ Id: > 0 } item] && item.Id != font.GlyphFor(source[0]) ? item.Id : null;
        }
    }
}
