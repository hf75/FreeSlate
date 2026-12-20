using System.Globalization;
using System.Text;
using FreeSlate.Fonts;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // CSS2 §15.3 name matching for rich field values. Names are decoded
    // locally. No @font-face, URL or file path is accepted here.
    readonly record struct RichFamily(string Name, bool Quoted = false);
    readonly Dictionary<Dict, (string Name, PdfFontCharacteristics Traits)> richDescriptors = [];
    readonly Dictionary<string, bool> richInstalled = new(StringComparer.OrdinalIgnoreCase);

    static IEnumerable<string> RichParts(string source, char separator)
    {
        char quote = '\0';
        int start = 0;
        var clean = new StringBuilder();
        for (int i = 0; i < source.Length; i++)
        {
            char c = source[i];
            if (c == '\\') { i++; continue; }
            if (quote != '\0') { if (c == quote) quote = '\0'; continue; }
            if (c is '\'' or '"') { quote = c; continue; }
            if (c == '/' && i+1 < source.Length && source[i+1] == '*')
            {
                clean.Append(source, start, i-start).Append(' ');
                int end = source.IndexOf("*/", i+2, StringComparison.Ordinal);
                if (end < 0) yield break;
                i = end+1;
                start = i+1;
            }
            else if (c == separator)
            {
                yield return clean.Append(source, start, i-start).ToString().Trim();
                clean.Clear();
                start = i+1;
            }
        }
        if (quote == '\0') yield return clean.Append(source, start, source.Length-start).ToString().Trim();
    }

    static RichFamily[] FontNames(string value)
    {
        var result = new List<RichFamily>();
        foreach (var raw in RichParts(value, ','))
        {
            if (raw.Length == 0) return [];
            bool quoted = raw[0] is '\'' or '"';
            if (quoted && (raw.Length < 2 || raw[^1] != raw[0])) return [];
            int end = raw.Length - (quoted ? 1 : 0);
            var name = new StringBuilder();
            bool blank = false;
            for (int i = quoted ? 1 : 0; i < end; i++)
            {
                char c = raw[i];
                if (!quoted && char.IsWhiteSpace(c)) { blank = true; continue; }
                if (blank) { name.Append(' '); blank = false; }
                if (c != '\\')
                {
                    if (c == raw[0] && quoted || !quoted && c is ('\'' or '"' or '(' or ')')) return [];
                    name.Append(c);
                    continue;
                }
                if (++i == end) return [];
                int start = i;
                while (i < end && i-start < 6 && char.IsAsciiHexDigit(raw[i])) i++;
                if (i == start) name.Append(raw[i]);
                else
                {
                    int n = int.Parse(raw.AsSpan(start,i-start),NumberStyles.HexNumber,CultureInfo.InvariantCulture);
                    if (n == 0 || !Rune.IsValid(n)) return [];
                    name.Append(char.ConvertFromUtf32(n));
                    if (i >= end || !char.IsWhiteSpace(raw[i])) i--;
                    else if (raw[i] == '\r' && i+1 < end && raw[i+1] == '\n') i++;
                }
            }
            if (name.Length is > 0 and < 512) result.Add(new(name.ToString(),quoted));
            if (result.Count == 16) break;
        }
        return result.ToArray();
    }

    static int WeightDistance(int requested, int actual)
    {
        if (requested == actual) return 0;
        if (requested == 400 && actual == 500 || requested == 500 && actual == 400) return 1;
        return Math.Abs(requested-actual) + (requested <= 500 == (actual < requested) ? 2 : 1002);
    }

    static double StretchRatio(string value) => value switch
    {
        "UltraCondensed" => .5, "ExtraCondensed" => .625, "Condensed" => .75, "SemiCondensed" => .875,
        "SemiExpanded" => 1.125, "Expanded" => 1.25, "ExtraExpanded" => 1.5, "UltraExpanded" => 2, _ => 1
    };

    Dict? RichResource(Dict? available, string family, LabelStyle style)
    {
        if (available == null) return null;
        bool Match(string name) => name.Equals(family, StringComparison.OrdinalIgnoreCase);
        Dict? chosen = null;
        (bool Style, bool Caps, int Weight, double Stretch) best = default;
        foreach (var (key, raw) in available)
        {
            if (++operations > 8_000_000) throw new InvalidDataException("PDF rich font resource limit.");
            if (file.Dictionary(raw) is not { } font) continue;
            if (!richDescriptors.TryGetValue(font, out var item))
            {
                if (richDescriptors.Count >= 4096) throw new InvalidDataException("PDF rich font descriptor limit.");
                string name = PdfNameText.Display(file.Name(font.Get("BaseFont")));
                if (name.Length > 7 && name[6] == '+' && name.AsSpan(0,6).IndexOfAnyExceptInRange('A','Z') < 0)
                    name = name[7..];
                var child = file.Dictionary(file.Array(font.Get("DescendantFonts")).FirstOrDefault());
                var descriptor = file.Dictionary((child ?? font).Get("FontDescriptor"));
                item = (name, CharacterProperties.Read(file, descriptor, name));
                richDescriptors.Add(font, item);
            }
            var face = item.Traits;
            if (!Match(key) && !Match(item.Name) && !Match(face.FontFamily)) continue;
            var score = (face.Italic != style.Italic, face.SmallCap != style.SmallCaps,
                WeightDistance(style.Weight, face.FontWeight), Math.Abs(StretchRatio(face.FontStretch)-style.Stretch));
            if (chosen == null || score.CompareTo(best) < 0) (best, chosen) = (score, font);
            if (best == default) break;
        }
        return chosen;
    }

    PdfFont? LocalRichFace(string family, LabelStyle style)
    {
        if (family.Length > 256) return null;
        if (!richInstalled.TryGetValue(family, out bool installed))
        {
            if (richInstalled.Count >= 256) return null;
            // Share the page's font inventory, including memory-only faces.
            richInstalled[family] = installed = file.LocalFonts.Faces(family)
                .Any(f => f.Embedded == null || f.Embedded.Value is { Length: > 0 });
        }
        if (!installed) return null;
        string key = family + (style.Bold ? "-Bold" : "") + (style.Italic ? "-Italic" : "");
        if (!labelFonts.TryGetValue(key, out var font))
            labelFonts[key] = font = new() { ["BaseFont"] = key, ["Encoding"] = "WinAnsiEncoding",
                ["FontDescriptor"] = new Dict { ["FontFamily"] = PdfFile.TextBytes(family),
                    ["Flags"] = style.Italic ? 96 : 32, ["FontWeight"] = (double)style.Weight } };
        return Font(font);
    }

    PdfFont[] RichFaces(LabelStyle style)
    {
        var selected = new List<PdfFont>();
        RichFamily[] families = style.Families.Length == 0 ? [new(style.Font.Characteristics.FontFamily)] : style.Families;
        var available = file.Dictionary(style.Resources.Get("Font"));
        foreach (var requested in families)
        {
            string family = requested.Name;
            if (RichResource(available, family, style) is { } resource)
            {
                selected.Add(ValueFont(resource, style.Editing));
                continue;
            }
            string alias = family.ToLowerInvariant();
            if (alias is "cour" or "courier" or "courier new" or "courier std" or "tiro" or "times" or
                "times-roman" or "times new roman" or "zadb" or "zapfdingbats" or "helv" or "helvetica" or
                "arial" or "symbol" || !requested.Quoted && alias is ("monospace" or "serif" or "sans-serif"))
                selected.Add(LabelFont(family, style.Bold, style.Italic));
            else if (!requested.Quoted && alias is ("cursive" or "fantasy"))
                selected.Add(LocalRichFace(alias == "cursive" ? "Segoe Script" : "Impact", style) ??
                    LabelFont("Helvetica", style.Bold, style.Italic));
            else if (LocalRichFace(family, style) is { } local) selected.Add(local);
        }
        if (selected.Count == 0) selected.Add(LabelFont("Helvetica", style.Bold, style.Italic));
        return selected.Distinct().ToArray();
    }
}
