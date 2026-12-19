using System.Text;

namespace FreeSlate.Pdf;

static partial class PdfFontTables
{
    static string[] Words(string value) => value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);

    static class Lookup
    {
        public static readonly Dictionary<string, string> Glyphs = Words(AdobeGlyphList)
            .Select(pair => pair.Split(':')).ToDictionary(pair => pair[0],
                pair => string.Concat(pair[1].Split(',').Select(h => char.ConvertFromUtf32(Convert.ToInt32(h, 16)))));
        public static readonly Dictionary<string, int> Metrics = MetricNames
            .Select((name, i) => (name, i)).ToDictionary(t => t.name, t => t.i);
    }

    /// <summary>Adobe Glyph List algorithm, including suffixes, ligatures and non-BMP code points.</summary>
    public static string Unicode(string name)
    {
        if (Lookup.Glyphs.TryGetValue(name, out var value)) return value;
        if (name.Length > 256) return "";
        int suffix = name.IndexOf('.');
        if (suffix >= 0) name = name[..suffix];
        var text = new StringBuilder();
        foreach (var part in name.Split('_'))
        {
            if (Lookup.Glyphs.TryGetValue(part, out value)) text.Append(value);
            else if (part.StartsWith("uni", StringComparison.Ordinal) && part.Length % 4 == 3)
            {
                int start = text.Length;
                for (int i = 3; i < part.Length; i += 4)
                {
                    if (!Scalar(part.AsSpan(i, 4), out int code)) { text.Length = start; break; }
                    text.Append((char)code);
                }
            }
            else if (part.Length is >= 5 and <= 7 && part[0] == 'u' && Scalar(part.AsSpan(1), out int code))
                text.Append(char.ConvertFromUtf32(code));
        }
        return text.ToString();

        static bool Scalar(ReadOnlySpan<char> hex, out int code)
        {
            code = 0;
            // AGL 2.0 requires uppercase hexadecimal in production names.
            foreach (char digit in hex)
            {
                if (digit is >= '0' and <= '9') code = 16*code + digit-'0';
                else if (digit is >= 'A' and <= 'F') code = 16*code + digit-'A'+10;
                else return false;
            }
            return Rune.IsValid(code);
        }
    }

    public static string[] Encoding(string name) => name switch
    {
        "WinAnsiEncoding" => WinAnsi,
        "MacRomanEncoding" => MacRoman,
        "MacExpertEncoding" => MacExpert,
        "SymbolEncoding" => Symbol,
        "ZapfDingbatsEncoding" => ZapfDingbats,
        _ => Standard
    };

    public static int StandardWidth(string font, string? glyph)
    {
        if (font is "Courier" or "Courier-Bold" or "Courier-Oblique" or "Courier-BoldOblique") return 600;
        if (glyph == null || !Lookup.Metrics.TryGetValue(glyph, out int index)) return -1;
        var widths = font switch
        {
            "Helvetica" or "Helvetica-Oblique" => HelveticaWidths,
            "Helvetica-Bold" or "Helvetica-BoldOblique" => HelveticaBoldWidths,
            "Times-Roman" => TimesRomanWidths,
            "Times-Bold" => TimesBoldWidths,
            "Times-Italic" => TimesItalicWidths,
            "Times-BoldItalic" => TimesBoldItalicWidths,
            "Symbol" => SymbolWidths,
            "ZapfDingbats" => ZapfDingbatsWidths,
            _ => null
        };
        return widths != null && widths[index] > 0 ? widths[index] : -1;
    }
}
