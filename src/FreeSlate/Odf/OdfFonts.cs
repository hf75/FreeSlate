using FreeSlate.Fonts;

namespace FreeSlate.Odf;

/// <summary>
/// The fonts that stand in for those a computer lacks. The programs that write OpenDocument choose them otherwise than Word: by names whose
/// letters are as wide, then by words in the name and the class the file gives the font, whatever its pitch (measured with LibreOffice 26.8, a line in
/// each of 546 names, without a class, as serif and as sans serif, and in 17 kinds of names no computer has with all classes).
/// </summary>
static class OdfFonts
{
    const string Serif = "Times New Roman", Sans = "Arial", Fixed = "Courier New", Even = "Consolas", Plain = "DejaVu Sans";

    /// <summary>Families known by their names, whatever class a file gives them. For those LibreOffice brings with it: what Windows and Office have whose letters are about as wide.</summary>
    static readonly Dictionary<string, string> Known = Table(
        (Serif, "Thorndale|Thorndale AMT|Times|Times-Roman|Timmons|CG Times|Nimbus Roman|Nimbus Roman No9 L|FreeSerif|New York|Liberation Serif|MS Serif|Tms Rmn|Roman"),
        (Sans, "Albany|Albany AMT|Andale Sans|Andale Sans UI|Helvetica|Nimbus Sans|Nimbus Sans L|NimbusSans|FreeSans|Arimo|Geneva|Chicago|Univers|Frutiger|Segoe|Lucida Grande|Sans|SansSerif|sans-serif|Small Fonts|Helv|Liberation Sans"), ("Microsoft Sans Serif", "MS Sans Serif"),
        (Fixed, "Cumberland|Cumberland AMT|Nimbus Mono L|Nimbus Mono PS|FreeMono|Monaco|Letter Gothic|Andale Mono|American Typewriter|Lucida Typewriter|Courier|Mono|Monospaced|monospace|Liberation Mono"),
        ("Verdana", "DejaVu Sans"), ("Tahoma", "DejaVu Sans Condensed"), ("Bookman Old Style", "DejaVu Serif"), ("Century Schoolbook", "DejaVu Serif Condensed"), ("Lucida Console", "DejaVu Sans Mono"),
        (Plain, "Bitstream Vera Sans"), ("DejaVu Serif", "Bitstream Vera Serif"), ("DejaVu Sans Mono", "Bitstream Vera Sans Mono"), ("Georgia", "Charter|Bitstream Charter"), ("Century Gothic", "ITC Avant Garde Gothic|Conga"),
        ("Bookman Old Style", "Bookman|ITC Bookman"), ("Book Antiqua", "Palatino"), ("Century Schoolbook", "New Century Schoolbook|Century Schoolbook L"), ("Monotype Corsiva", "Zapf Chancery"),
        ("Arial Narrow", "Helvetica Narrow|Helvetica-Narrow|Univers Condensed"), ("Segoe UI", "Open Sans"), ("Tahoma", "Angsana New|BrowalliaUPC|Garuda"), ("Comic Sans MS", "cursive"),
        ("MS Mincho", "HG Mincho Light J|HG Mincho J|HG Mincho L|HG Mincho|Mincho"), ("MS PGothic", "IPAPGothic|IPA PGothic"), ("MS PMincho", "IPAPMincho|IPA PMincho"), ("MS Gothic", "HG Gothic J|HG Gothic B|HG Gothic|Gothic"),
        ("SimSun", "FZSongTi"));

    static Dictionary<string, string> Table(params (string Font, string Names)[] rows) =>
        rows.SelectMany(r => r.Names.Split('|').Select(n => (n, r.Font))).ToDictionary(r => r.n, r => r.Font, StringComparer.OrdinalIgnoreCase);

    /// <summary>The families to take one after the other where a computer lacks a font, or an empty list for a font that has its own.</summary>
    public static List<string> StandIns(OdfFont font)
    {
        var name = font.Family;
        // Of a list the first that is there is taken; those LibreOffice brings with it always are, and here what stands for them.
        List<string> result = [.. font.Others.Prepend(name).SelectMany(f => Brought(f) is { } instead ? new[] { f, instead } : [f])];
        bool Has(string word) => name.Contains(word, StringComparison.OrdinalIgnoreCase);
        // Old names of Windows for the letters of other languages: "Arial CE".
        if (ForLanguages.FirstOrDefault(e => name.EndsWith(e, StringComparison.OrdinalIgnoreCase)) is { } ending)
            result.Add(name[..^ending.Length]);
        // Then what is known of one of them.
        var known = font.Others.Prepend(name).Select(f => Known.GetValueOrDefault(f)).OfType<string>().ToList();
        result.AddRange(known);
        if (known.Count == 0 && MetricTwins.Of(name).Count == 0 && MetricTwins.OriginalOf(name) == null && !Has("Symbol") && !Has("Dingbats") && !Has("Wingdings") && name.All(c => c < 0x250))
            result.Add(ByWords(name, font.Generic));
        return [.. result.Where(r => !string.Equals(r, name, StringComparison.OrdinalIgnoreCase)).Distinct(StringComparer.OrdinalIgnoreCase)];
    }

    static readonly string[] ForLanguages = [" CE", " CYR", " Greek", " TUR", " Baltic"];

    /// <summary>What stands for a font LibreOffice brings with it; null for others.</summary>
    static string? Brought(string name) => MetricTwins.OriginalOf(name) ?? (name.StartsWith("DejaVu ", StringComparison.OrdinalIgnoreCase) || name.StartsWith("Liberation ", StringComparison.OrdinalIgnoreCase)
        || name.Equals("Open Sans", StringComparison.OrdinalIgnoreCase) ? Known.GetValueOrDefault(name) : null);

    /// <summary>The font for a name that is known nowhere, by the words in it and its class.</summary>
    static string ByWords(string name, string? generic)
    {
        bool Has(string word) => name.Contains(word, StringComparison.OrdinalIgnoreCase);
        var sans = Has("Sans") || Has("Gothic");
        if (Has("Serif") && !sans)
            return Serif;
        if (Has("Condensed") || Has("Narrow"))
            return generic == "roman" ? Known["DejaVu Serif Condensed"] : "Arial Narrow";
        if (generic == "script")
            return "Comic Sans MS";
        if ((Has("Bold") || Has("Black")) && generic is not ("roman" or "decorative" or "modern"))
            return "Arial Black";
        if (Has("Typewriter") || Has("Mono") || Has("Fixed"))
            return sans ? generic == "roman" ? Fixed : Even : generic switch { "roman" when !Has("Typewriter") => Serif, "swiss" => Even, _ => Fixed };
        if (sans)
            return generic switch { "roman" => Serif, "modern" => Even, _ => Sans };
        return generic switch { "roman" or "decorative" => Serif, "swiss" => Sans, "modern" => Fixed, _ => Plain };
    }
}
