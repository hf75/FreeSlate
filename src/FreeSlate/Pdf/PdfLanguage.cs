using System.Collections.Frozen;
using System.Text.Json;

namespace FreeSlate.Pdf;

/// <summary>Language tags for PDF text strings, including older RFC 3066
/// registrations. RFC 5646 2.2.9 distinguishes registry membership from
/// syntax. The lookup is local and independent of installed locales.</summary>
static class PdfLanguage
{
    static readonly FrozenSet<string> languages, extended, scripts, regions, variants, historic;
    internal static readonly string RegistryDate;

    static PdfLanguage()
    {
        using var stream=typeof(PdfLanguage).Assembly.GetManifestResourceStream("PdfLanguageRegistry.json")
            ?? throw new InvalidDataException("Missing language subtag registry.");
        using var data=JsonDocument.Parse(stream);
        var root=data.RootElement;
        RegistryDate=root.GetProperty("date").GetString()!;
        FrozenSet<string> Set(string kind) => root.GetProperty(kind).EnumerateArray().Select(s=>s.GetString()!)
            .ToFrozenSet(StringComparer.OrdinalIgnoreCase);
        languages=Set("language");
        extended=Set("extlang");
        scripts=Set("script");
        regions=Set("region");
        variants=Set("variant");
        historic=Set("grandfathered");
    }

    // The byte-oriented ESC convention is narrower than a Lang entry.
    // Exclude longer languages, scripts, numeric regions and private tags.
    internal static bool EscapeTag(string? tag) =>
        tag is { Length:2 or 5 } && char.IsAsciiLetter(tag[0]) && char.IsAsciiLetter(tag[1]) &&
        languages.Contains(tag[..2]) && (tag.Length==2 || tag[2]=='-' && char.IsAsciiLetter(tag[3]) &&
        char.IsAsciiLetter(tag[4]) && regions.Contains(tag[3..]));

    // 7.7.2 and 14.9.2. An explicit but invalid language cannot
    // be used for speech or to select a writing direction.
    public static string Known(string tag) => Valid(tag) ? tag : "";

    public static bool Valid(string tag)
    {
        if (tag.Length==0 || !tag.All(c=>c=='-' || char.IsAsciiLetterOrDigit(c))) return false;
        if (historic.Contains(tag)) return true;
        // Reject empty and overlong components without allocating a
        // string array proportional to an untrusted string's length.
        int part=0;
        foreach (char c in tag)
        {
            if (c=='-')
            {
                if (part==0) return false;
                part=0;
            }
            else if (++part>8) return false;
        }
        if (part==0) return false;
        int offset=0;
        string Read()
        {
            if (offset>=tag.Length) return "";
            int start=offset, end=tag.IndexOf('-',start);
            if (end<0) end=tag.Length;
            offset=end+1;
            return tag[start..end];
        }

        string primary=Read();
        if (primary is "x" or "X") return offset<tag.Length;
        if (!languages.Contains(primary)) return false;
        string item=Read();
        if (item.Length==3 && char.IsAsciiLetter(item[0]))
        {
            // Extended language positions two and three are reserved.
            if (!extended.Contains(primary+"-"+item)) return false;
            item=Read();
        }
        if (item.Length==4 && char.IsAsciiLetter(item[0]))
        {
            if (!scripts.Contains(item)) return false;
            item=Read();
        }
        if (item.Length is 2 or 3)
        {
            if (!regions.Contains(item)) return false;
            item=Read();
        }
        HashSet<string>? seen=null;
        while (item.Length>1)
        {
            if (!variants.Contains(item) || !(seen ??= new(StringComparer.OrdinalIgnoreCase)).Add(item)) return false;
            item=Read();
        }
        while (item.Length==1)
        {
            if (item is "x" or "X") return offset<tag.Length;
            if (!(seen ??= new(StringComparer.OrdinalIgnoreCase)).Add(item)) return false;
            item=Read();
            if (item.Length<2) return false;
            do item=Read(); while (item.Length>1);
        }
        return item.Length==0;
    }
}
