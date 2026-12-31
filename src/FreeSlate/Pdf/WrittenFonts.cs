using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using FreeSlate.Text;

namespace FreeSlate.Pdf;

/// <summary>The fonts that the steps of a session have embedded. The next text gets its letters from them, and they get those they lack,
/// so that a document does not have another font for each text.</summary>
sealed partial class WrittenFonts
{
    // The latest place comes last. An undone step can have made a font, and the states of a document can have it at different places.
    readonly List<(FontData Font,Reference Id)> known = [];

    internal void Add(FontData font,Reference id)
    {
        known.Remove((font,id));
        known.Add((font,id));
    }

    /// <summary>Where the document has a font, and what the glyphs that it has there stand for.</summary>
    internal (Reference Id,SortedDictionary<uint,string> Glyphs)? Find(PdfFile.PlannedObjects objects,FontData font)
    {
        for (int i = known.Count-1; i >= 0; i--)
            if (known[i].Font == font && Glyphs(objects,font,known[i].Id) is { } glyphs) return (known[i].Id,glyphs);
        return null;
    }

    /// <summary>The document has got new bytes, in which its objects have other numbers.</summary>
    internal void Renumber(PdfFile.PlannedObjects objects,Func<Reference,Reference?> number)
    {
        foreach (var font in known.Select(k => k.Font).Distinct().ToArray())
            if (Find(objects,font) is var (id,_) && number(id) is { } now) Add(font,now);
    }

    /// <summary>Letters have been taken out of the fonts.</summary>
    internal void Clear() => known.Clear();

    [GeneratedRegex("beginbfchar(.*?)endbfchar",RegexOptions.Singleline)]
    private static partial Regex Entries();

    [GeneratedRegex("<([0-9A-F]{4})> <((?:[0-9A-F]{4})*)>")]
    private static partial Regex Entry();

    // As Typesetter writes it. Null if something else is there.
    static SortedDictionary<uint,string>? Glyphs(PdfFile.PlannedObjects objects,FontData font,Reference id)
    {
        if (objects.Dictionary(id) is not { Stream:null } d || objects.Dictionary(d.Get("ToUnicode")) is not { Stream:not null } map ||
            objects.Resolve(d.Get("DescendantFonts")) is not object?[] { Length:1 } inner || objects.Dictionary(inner[0]) is not { } child ||
            objects.Resolve(child.Get("W")) is not object?[] widths) return null;
        var glyphs = new SortedDictionary<uint,string>();
        for (int i = 0; i+1 < widths.Length; i += 2)
        {
            if (objects.Resolve(widths[i+1]) is not object?[] list) return null;
            for (int k = 0; k < list.Length; k++)
            {
                uint glyph = (uint)(objects.File.Num(widths[i])+k);
                if (Math.Abs(objects.File.Num(list[k])-Typesetter.Width(font,glyph)) > .01) return null;
                glyphs[glyph] = "";
            }
        }
        // The name tells which glyphs of which instance they are, if the font is not embedded completely.
        string name = objects.Name(child.Get("BaseFont"));
        if (name != Typesetter.Name(font,null) && name != Typesetter.Name(font,glyphs.Keys)) return null;
        foreach (Match part in Entries().Matches(Encoding.Latin1.GetString(objects.File.Decode(map))))
            foreach (Match entry in Entry().Matches(part.Groups[1].Value))
                if (uint.Parse(entry.Groups[1].Value,NumberStyles.HexNumber) is var glyph && glyphs.ContainsKey(glyph))
                    glyphs[glyph] = Encoding.BigEndianUnicode.GetString(Convert.FromHexString(entry.Groups[2].Value));
        return glyphs;
    }
}
