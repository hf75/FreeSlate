using System.Text;
using System.Text.RegularExpressions;
using FreeSlate.Docx.Layout;
using FreeSlate.Fonts;
using FreeSlate.Text;

namespace FreeSlate.Pdf;

/// <summary>What the fonts of a PDF document are called by programs that set text themselves, and how high their lines are there.</summary>
sealed partial class FlowFonts(FontLocator locator)
{
    readonly FontResolver fonts = locator == FontLocator.Default ? FontResolver.Word : FontResolver.Of(locator);
    readonly Dictionary<PdfFont,string> names = new(ReferenceEqualityComparer.Instance);
    readonly Dictionary<(string,bool,bool),(double Above,double Below)> heights = [];

    /// <summary>To which part of a point sizes are rounded.</summary>
    internal double Step { get; init; } = .5;
    /// <summary>Whether several spaces side by side stay, which place words in cells.</summary>
    internal bool Spaces { get; init; }
    /// <summary>Whether everything that a program draws in one go belongs together, however many spaces are in it.</summary>
    internal bool Whole { get; init; }
    /// <summary>Whether the clip path of a text is the cell in which its lines have been divided.</summary>
    internal bool Framed { get; init; }
    /// <summary>Whether the texts keep where each of their letters stands.</summary>
    internal bool Placed { get; init; }

    /// <summary>Families that this computer does not have, and what takes their place.</summary>
    internal Dictionary<string,(string Instead,bool Serif,bool Even)> Missing { get; } = new(StringComparer.OrdinalIgnoreCase);

    internal string Name(PdfFont? font)
    {
        if (font == null) return "Arial";
        if (names.TryGetValue(font,out var known)) return known;
        string family = font.Family, instead = font.Substitute;
        family = MetricTwins.OriginalOf(family) ?? family;
        instead = MetricTwins.OriginalOf(instead) ?? instead;
        if (family == instead) return names[font] = family;
        // The names of many fonts have no spaces, and those of others are nothing but an abbreviation.
        string own = Words().Replace(family," ").Replace("Deja Vu","DejaVu");
        if (own.Length < 4 || own.Length > 31 || !own.All(c => char.IsLetter(c) || c == ' ') || !own.Any(char.IsLower) || font.Type3 != null) return names[font] = instead;
        if (fonts.TryResolveFamily(own,false,false) == null) Missing[own] = (instead,font.Characteristics.Serifed,!font.Characteristics.Proportional);
        return names[font] = own;
    }

    [GeneratedRegex("(?<=[a-z])(?=[A-Z])")]
    private static partial Regex Words();

    [GeneratedRegex(@"\b((Semi|Demi|Extra|Ultra) ?bold|Demi|Bold|Black|Heavy|Ultra)\b",RegexOptions.IgnoreCase)]
    private static partial Regex Weights();

    readonly Dictionary<PdfFont,(bool Bold,bool Italic)> styles = new(ReferenceEqualityComparer.Instance);

    /// <summary>Whether a font is the bold or the italic one of its family. The letters of a family like "Segoe UI Semibold" are strong without being bold.</summary>
    internal (bool Bold,bool Italic) Style(PdfFont font)
    {
        if (styles.TryGetValue(font,out var known)) return known;
        if (locator.NamedFaces(font.Name).FirstOrDefault() is { } face) return styles[font] = (face.Bold,face.Italic);
        string family = Name(font);
        bool bold = font.Bold;
        if (bold && Weights().IsMatch(family)) bold = font.Name.Replace("-","").Replace(family.Replace(" ",""),"",StringComparison.OrdinalIgnoreCase).Contains("Bold",StringComparison.OrdinalIgnoreCase);
        return styles[font] = (bold,font.Slanted);
    }

    // Annex D.5. What the numbers of the font Symbol stand for.
    static readonly Lazy<(Dictionary<char,char> Meant,Dictionary<char,char> Numbered)> signs = new(() =>
    {
        var (meant,numbered) = (new Dictionary<char,char>(),new Dictionary<char,char>());
        for (int code = 0x20; code < 256; code++)
        {
            if (PdfFontTables.Symbol[code] is not (not ".notdef" and var name) || PdfFontTables.Unicode(name) is not [var sign]) continue;
            char own = (char)(0xf000 | code), letter = sign switch { '\u2206' => '\u0394', _ => sign.ToString().Normalize(NormalizationForm.FormKC)[0] };
            meant[own] = letter;
            numbered.TryAdd(sign,own);
            numbered.TryAdd(letter,own);
        }
        return (meant,numbered);
    });

    /// <summary>The character of a sign that a text in the font Symbol gives by its number there, from U+F020 on.</summary>
    internal static char Meant(char sign) => signs.Value.Meant.GetValueOrDefault(sign,sign);

    /// <summary>The number that a sign has in the font Symbol, as programs like Word write it.</summary>
    internal static char Numbered(char sign) => sign == ' ' ? sign : signs.Value.Numbered.GetValueOrDefault(sign,sign);

    /// <summary>Whether a font has a character.</summary>
    internal bool Has(string family,bool bold,bool italic,char sign) => fonts.Resolve(Missing.TryGetValue(family,out var other) ? other.Instead : family,bold,italic).Data.GlyphFor(sign) != 0;

    readonly Dictionary<(string,bool,bool,string,string),double> pairs = [];

    /// <summary>How much further two letters of a font are from each other than their widths say, in ems, for a program that moves such pairs.</summary>
    internal double Pair(string family,bool bold,bool italic,string first,string second)
    {
        if (Missing.ContainsKey(family)) return 0;
        if (pairs.TryGetValue((family,bold,italic,first,second),out double known)) return known;
        var font = fonts.Resolve(family,bold,italic).Data;
        double Wide(string kern) => font.GlyphsWithFeatures(first+second,[kern,"-liga","-clig","-calt"]).Sum(g => g.Advance);
        return pairs[(family,bold,italic,first,second)] = Wide("kern")-Wide("-kern");
    }

    FontData Data(string family,bool bold,bool italic) => fonts.Resolve(Missing.TryGetValue(family,out var other) ? other.Instead : family,bold,italic).Data;

    /// <summary>Which part of a line of the font is above the letters' line.</summary>
    internal double Ratio(string family,bool bold,bool italic) => Data(family,bold,italic).AscentRatio;

    /// <summary>How wide a letter of the font is, in ems.</summary>
    internal double Wide(string family,bool bold,bool italic,char sign) => Data(family,bold,italic).GlyphsWithFeatures(sign.ToString(),[]).Sum(g => g.Advance);

    /// <summary>Whether it is known how high its lines are.</summary>
    internal bool Known(string family) => !Missing.ContainsKey(family);

    /// <summary>How far a line of the font reaches above and below the letters' line, for a size of one.</summary>
    internal (double Above,double Below) Height(string family,bool bold,bool italic)
    {
        if (heights.TryGetValue((family,bold,italic),out var known)) return known;
        var font = fonts.Resolve(Missing.TryGetValue(family,out var other) ? other.Instead : family,bold,italic).Data;
        var (above,below) = WordFonts.LineMetrics(font,1000);
        return heights[(family,bold,italic)] = (above/1000,below/1000);
    }
}
