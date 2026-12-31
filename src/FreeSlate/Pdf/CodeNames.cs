using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace FreeSlate.Pdf;

/// <summary>9.10.3. A font that comes with a file tells what its codes stand for, as a rule only for the letters that the file has
/// shown so far. This notes what new letters add, so that they can be found and copied like the others.</summary>
sealed partial class CodeNames(PdfFile.PlannedObjects objects)
{
    readonly Dictionary<Dict,SortedDictionary<string,string>> fonts = new(ReferenceEqualityComparer.Instance);

    /// <summary>A code that new text uses.</summary>
    internal void Use(PdfFont font,byte[] code)
    {
        int end = 0;
        var letter = font.Next(code,ref end);
        if (letter.Text.Length == 0 || letter.Source is not (PdfUnicodeSource.EmbeddedMap or PdfUnicodeSource.Recovery) || font.Definition.Number == null) return;
        if (!fonts.TryGetValue(font.Definition,out var codes)) fonts[font.Definition] = codes = [];
        codes[Convert.ToHexString(code)] = letter.Text;
    }

    internal void Write()
    {
        foreach (var (font,codes) in fonts)
        {
            var id = objects.File.ReferenceTo(font);
            byte[] map = objects.File.Dictionary(font.Get("ToUnicode")) is { Stream:not null } known ? objects.File.Decode(known) :
                "/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n/CIDSystemInfo <</Registry (Adobe) /Ordering (UCS) /Supplement 0>> def\n/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\nendcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n"u8.ToArray();
            if (Extended(Encoding.Latin1.GetString(map),codes) is { } more) objects.Set(id,"ToUnicode",objects.Add(PageOverlay.Stream(Encoding.Latin1.GetBytes(more))));
        }
    }

    [GeneratedRegex(@"begincodespacerange(.*?)endcodespacerange",RegexOptions.Singleline)]
    private static partial Regex Spaces();

    [GeneratedRegex(@"<\s*([0-9A-Fa-f\s]+)>\s*<\s*([0-9A-Fa-f\s]+)>")]
    private static partial Regex Range();

    // The new lines come at the end of the program.
    static string? Extended(string map,SortedDictionary<string,string> codes)
    {
        int end = map.LastIndexOf("endcmap",StringComparison.Ordinal);
        if (end < 0) return null;
        var spaces = Spaces().Matches(map).SelectMany(m => Range().Matches(m.Groups[1].Value)).Select(m => (Bare(m.Groups[1].Value),Bare(m.Groups[2].Value))).ToArray();
        var text = new StringBuilder();
        var missing = codes.Keys.Where(c => !spaces.Any(s => s.Item1.Length == c.Length && Within(c,s))).Select(c => c.Length).Distinct().ToArray();
        if (missing.Length != 0)
        {
            text.Append(missing.Length).Append(" begincodespacerange\n");
            foreach (int length in missing) text.Append('<').Append('0',length).Append("> <").Append('F',length).Append(">\n");
            text.Append("endcodespacerange\n");
        }
        foreach (var part in codes.Chunk(100))
        {
            text.Append(part.Length).Append(" beginbfchar\n");
            foreach (var (code,said) in part) text.Append('<').Append(code).Append("> <").Append(Convert.ToHexString(Encoding.BigEndianUnicode.GetBytes(said))).Append(">\n");
            text.Append("endbfchar\n");
        }
        return map[..end]+(end > 0 && map[end-1] is not ('\n' or '\r') ? "\n" : "")+text+map[end..];

        static string Bare(string digits) => string.Concat(digits.Where(char.IsAsciiHexDigit));

        // 9.7.6.2. Each byte of a code has a range of its own.
        static bool Within(string code,(string First,string Last) space)
        {
            if (space.Last.Length != code.Length) return false;
            for (int i = 0; i+1 < code.Length; i += 2)
            {
                byte One(string hex) => byte.Parse(hex.AsSpan(i,2),NumberStyles.HexNumber);
                if (One(code) < One(space.First) || One(code) > One(space.Last)) return false;
            }
            return true;
        }
    }
}
