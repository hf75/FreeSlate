using System.Collections.Concurrent;
using FreeSlate.Fonts;

namespace FreeSlate.Text;

/// <summary>
/// A font chosen for a run: the file to measure with and whether the browser has to synthesize the style;
/// <paramref name="WidenedBold"/>: bold of a PostScript font without a bold face, which PowerPoint simulates by wider
/// advances alone (<see cref="FontData.WidenedBold"/>), its glyphs drawn as they are.
/// </summary>
public sealed record ResolvedFont(FontData Data, bool SyntheticBold, bool SyntheticItalic, bool WidenedBold = false);

/// <summary>
/// Maps a typeface and style to a font file. A family the machine lacks is its metric twin where one is there, the best of
/// them first (Celeborn CF, else Carlito, for Calibri; see MetricTwins); other missing families fall back to Calibri like in
/// PowerPoint, whatever their panose or pitch family say (measured: serif, monospaced, script and unknown fonts all become
/// Calibri), else to a common sans serif, else to the system's own (FontLocator.SystemDefault); the fallback is written
/// into the CSS, so the browser draws with the font the layout was measured with.
/// </summary>
public sealed class FontResolver(FontLocator locator)
{
    static readonly string[] Fallbacks = ["Calibri", "Arial", "Liberation Sans", "DejaVu Sans"];

    /// <summary>Font files, shared by all resolvers; a presentation's embedded fonts stay with its resolver.</summary>
    static readonly ConcurrentDictionary<string, FontData> Files = new(StringComparer.OrdinalIgnoreCase);

    readonly ConcurrentDictionary<string, FontData> embedded = new(StringComparer.Ordinal);
    readonly ConcurrentDictionary<(string, bool, bool), ResolvedFont?> cache = new();

    public static FontResolver Default { get; } = new(FontLocator.Default);

    public ResolvedFont Resolve(string family, bool bold, bool italic) =>
        Find(family, bold, italic) ?? Fallbacks.Select(f => Find(f, bold, italic)).FirstOrDefault(f => f != null)
        ?? (locator.SystemDefault is { } system ? Find(system, bold, italic) : null)
        ?? throw new InvalidOperationException("No font is installed (not even a system's own).");

    /// <summary>A typeface by its family's name or a name the family is known by (<see cref="Named"/>), or null.</summary>
    public ResolvedFont? TryResolveTypeface(string typeface, bool bold, bool italic) =>
        Find(typeface, bold, italic) ?? Named(typeface, bold, italic);

    /// <summary>A typeface by its family's own name only, or null.</summary>
    public ResolvedFont? TryResolveFamily(string family, bool bold, bool italic) => Find(family, bold, italic);

    /// <summary>The first of these families that is there, else the fallback.</summary>
    public ResolvedFont ResolveFirst(IEnumerable<string> families, bool bold, bool italic) =>
        families.Select(f => Find(f, bold, italic)).FirstOrDefault(f => f != null) ?? Resolve(families.FirstOrDefault() ?? "", bold, italic);

    /// <summary>A typeface of a presentation's text: the family, else the one PowerPoint takes for the name (<see cref="Named"/>), else the fallback.</summary>
    public ResolvedFont ResolveTypeface(string typeface, bool bold, bool italic) =>
        Find(typeface, bold, italic) ?? Named(typeface, bold, italic) ?? Resolve(typeface, bold, italic);

    /// <summary>
    /// The font for <paramref name="text"/>: the family (or the one PowerPoint takes for its name) if it is there and
    /// has every glyph, else the first of <paramref name="candidates"/> that has them, else that family (or the
    /// fallback) anyway.
    /// </summary>
    public ResolvedFont ResolveCovering(string family, bool bold, bool italic, string text, IEnumerable<string> candidates)
    {
        var found = Find(family, bold, italic) ?? Named(family, bold, italic);
        if (found != null && found.Data.Covers(text))
            return found;
        // A family that is not there at all is replaced like PowerPoint replaces it, if the substitute has the glyphs.
        if (found == null && Fallbacks.Select(f => Find(f, bold, italic)).FirstOrDefault(f => f != null) is { } substitute && substitute.Data.Covers(text))
            return substitute;
        foreach (var candidate in candidates)
        {
            if (Find(candidate, bold, italic) is { } alternative && alternative.Data.Covers(text))
                return alternative;
        }
        return found ?? Resolve(family, bold, italic);
    }

    /// <summary>Names PowerPoint takes for a family whatever follows them (measured with installed fonts).</summary>
    static readonly (string Prefix, string Family)[] NamePrefixes =
    [
        ("Arial", "Arial"), ("Helv", "Arial"), ("Times", "Times New Roman"), ("Courier", "Courier New"),
        ("Segoe", "Segoe UI"), ("Palatino", "Palatino Linotype"), ("Lucida Console", "Consolas"),
        ("Liberation Sans", "Arial"), ("Liberation Serif", "Times New Roman"), ("DejaVu Sans", "Verdana"),
    ];

    static readonly string[] StyleWords = ["Bold", "Italic", "Oblique", "Regular", "Light", "Semibold", "Medium", "Black", "Narrow", "Condensed"];

    /// <summary>
    /// The family PowerPoint draws for a typeface that is no family's name, or null (then it draws Calibri), measured
    /// with installed fonts. In this order: a style word run on is dropped (TahomaBold, VerdanaBold, Lucida ConsoleBold:
    /// the family, regular); a name beginning with Arial, Helv, Times, Courier, Segoe, Palatino or Lucida Console takes
    /// a family whatever follows (ArialMT, Arial-BoldMT, ArialNarrow, Helvetica Neue, TimesNewRomanPSMT, SegoeUI,
    /// Segoe UI Bold, Lucida ConsoleX: Arial, Times New Roman, Segoe UI, Consolas, in the run's style), as do the free
    /// families Liberation Sans, Liberation Serif and DejaVu Sans (Arial, Times New Roman, Verdana; Liberation Mono,
    /// DejaVu Serif, Arimo, Tinos, Carlito and Caladea stay unmatched); a trailing
    /// " Bold" or " Italic" sets the style (Cambria Bold); what follows a hyphen is dropped (Georgia-Bold, Tahoma-Foo:
    /// the family, regular). Other names stay unmatched (TahomaX, Tahoma Foo, Verdanaa, CambriaMath, Consola, XArial).
    /// </summary>
    ResolvedFont? Named(string typeface, bool bold, bool italic)
    {
        foreach (var word in StyleWords)
        {
            if (typeface.Length > word.Length && typeface.EndsWith(word, StringComparison.OrdinalIgnoreCase)
                && Find(typeface[..^word.Length], bold, italic) is { } runOn)
                return runOn;
        }
        foreach (var (prefix, family) in NamePrefixes)
        {
            if (typeface.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                return Find(family, bold, italic);
        }
        var words = typeface.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        var count = words.Length;
        var (styledBold, styledItalic) = (bold, italic);
        while (count > 1 && (words[count - 1].Equals("Bold", StringComparison.OrdinalIgnoreCase) || words[count - 1].Equals("Italic", StringComparison.OrdinalIgnoreCase)))
        {
            styledBold |= words[count - 1].Equals("Bold", StringComparison.OrdinalIgnoreCase);
            styledItalic |= words[count - 1].Equals("Italic", StringComparison.OrdinalIgnoreCase);
            count--;
        }
        if (count < words.Length && Find(string.Join(' ', words[..count]), styledBold, styledItalic) is { } styled)
            return styled;
        if (typeface.IndexOf('-') is > 0 and var hyphen && Find(typeface[..hyphen], bold, italic) is { } beforeHyphen)
            return beforeHyphen;
        return null;
    }

    ResolvedFont? Find(string family, bool bold, bool italic) => cache.GetOrAdd((family, bold, italic), key =>
    {
        // A family the machine lacks is the first of its metric twins that is there, with the family's own metrics (see MetricTwins).
        var faces = Usable(key.Item1);
        MetricTwin? twin = null;
        if (faces.Count == 0)
        {
            foreach (var candidate in MetricTwins.Of(key.Item1))
            {
                if (Usable(candidate.Family) is { Count: > 0 } found)
                {
                    (twin, faces) = (candidate, found);
                    break;
                }
            }
        }
        if (faces.Count == 0)
            return null;
        // A family without the style asked for gives the face nearest to it, the weight before the slant, and what is missing
        // is simulated: bold italic is the bold face slanted (Tahoma; Garamond, which has an italic face too), else the italic
        // face made bold (Calibri Light), as Word and PowerPoint set it and GDI's font mapper chooses.
        var face = faces.FirstOrDefault(f => f.Bold == key.Item2 && f.Italic == key.Item3)
            ?? faces.FirstOrDefault(f => f.Bold == key.Item2)
            ?? faces.FirstOrDefault(f => f.Italic == key.Item3)
            ?? faces[0];
        var data = face.Embedded?.Value is { } bytes
            ? embedded.GetOrAdd(face.Path, _ => new FontData(bytes, face.Path, face.Family))
            : face.Variations is { } variations
                ? Files.GetOrAdd($"{face.Path}#{face.Index}#{string.Join(',', variations)}", _ => new FontData(face.Path, face.Base ?? face.Family, face.Index, variations))
                : Files.GetOrAdd($"{face.Path}#{face.Index}", _ => new FontData(face.Path, face.Family, face.Index));
        var store = face.Embedded != null ? embedded : Files;
        var known = $"{face.Path}#{face.Index}";
        if (twin != null)
        {
            var own = data;
            known += "#as " + key.Item1;
            data = store.GetOrAdd(known, _ => own.StandingFor(MetricTwins.Metrics(key.Item1, face.Bold, face.Italic), twin));
        }
        // Bold of a variable font is its weight axis at 700 (the Bold instance), also where the presentation embeds the
        // same file as its bold face: PowerPoint shows it so (seen with an embedded Wix Madefor Display). A named
        // instance is a family of its own, whose bold is its bold instance or else simulated.
        if (key.Item2 && face.Variations == null && data.WeightAxis is { Default: < 600, Max: >= 600 })
        {
            var weighted = store.GetOrAdd(known + "#wght700", _ => data.Weighted(700));
            return new ResolvedFont(weighted, false, key.Item3 && !face.Italic);
        }
        if (key.Item2 && !face.Bold && data.IsPostScript)
        {
            var widened = store.GetOrAdd(known + "#widened", _ => data.Widened(FontData.WidenedBold));
            return new ResolvedFont(widened, false, key.Item3 && !face.Italic, WidenedBold: true);
        }
        return new ResolvedFont(data, key.Item2 && !face.Bold, key.Item3 && !face.Italic);
    });

    /// <summary>A family's faces, but embedded fonts that cannot be decoded.</summary>
    List<FontFace> Usable(string family) => locator.Faces(family).Where(f => f.Embedded == null || f.Embedded.Value != null).ToList();
}
