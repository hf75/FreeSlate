using FreeSlate.Fonts;

namespace FreeSlate.Odf;

/// <summary>
/// The fonts that stand in for those a computer lacks. The programs that write OpenDocument choose them otherwise than Word: by names whose
/// letters are as wide, then by a word in the name and by the class the file gives the font (measured with LibreOffice 26.8, a line in each
/// of 546 names, without a class, as serif and as sans serif).
/// </summary>
static class OdfFonts
{
    const string Serif = "Times New Roman", Sans = "Arial", Fixed = "Courier New", Plain = "DejaVu Sans";

    /// <summary>Families known by their names, whatever class a file gives them. For those LibreOffice brings with it: what Windows and Office have whose letters are about as wide.</summary>
    static readonly Dictionary<string, string> Known = Table(
        (Serif, "Thorndale|Thorndale AMT|Times|Times-Roman|Timmons|CG Times|Nimbus Roman|Nimbus Roman No9 L|FreeSerif|New York|Liberation Serif"),
        (Sans, "Albany|Albany AMT|Andale Sans|Andale Sans UI|Helvetica|Nimbus Sans|Nimbus Sans L|NimbusSans|FreeSans|Arimo|Geneva|Chicago|Univers|Frutiger|Segoe|Lucida Grande|Sans|SansSerif|sans-serif|Small Fonts|Liberation Sans"),
        (Fixed, "Cumberland|Cumberland AMT|Nimbus Mono L|Nimbus Mono PS|FreeMono|Monaco|Letter Gothic|Andale Mono|American Typewriter|Fixed|Monospaced|monospace|Liberation Mono"),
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
        List<string> result = [.. font.Others];
        var name = font.Family;
        bool Has(string word) => name.Contains(word, StringComparison.OrdinalIgnoreCase);
        if (Known.TryGetValue(name, out var known))
            result.Add(known);
        else if (MetricTwins.Of(name).Count == 0 && MetricTwins.OriginalOf(name) == null && !Has("Symbol") && !Has("Dingbats") && !Has("Wingdings") && name.All(c => c < 0x250))
            result.Add(Has("Serif") ? Serif : Has("Mono") ? Fixed : Has("Condensed") || Has("Narrow") ? "Arial Narrow" : Has("Bold") || Has("Black") ? "Arial Black" : font.Generic switch
            {
                "roman" or "decorative" => Serif, "swiss" => Sans, "modern" => Fixed, _ => Has("Sans") || Has("Gothic") ? Sans : Plain,
            });
        return [.. result.Where(r => !string.Equals(r, name, StringComparison.OrdinalIgnoreCase)).Distinct(StringComparer.OrdinalIgnoreCase)];
    }
}
