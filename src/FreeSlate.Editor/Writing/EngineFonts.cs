using System.Collections.Concurrent;
using Avalonia.Platform;
using FreeSlate.Fonts;

namespace FreeSlate.Editor.Writing;

/// <summary>
/// The fonts the editor gives the engine beside those of the system. Inter, which the interface shows and the tones set text in, from
/// Avalonia's package, so that a document looks alike where Inter is not installed; its weights other than regular and bold are
/// families of their own, as Word names them ("Inter SemiBold"); it has no italics, which the engine slants. And the shelf (see
/// Families): free families that come with the editor, most of them the metric twins of Office's fonts, which stand in for those
/// where they are not installed (Fonts.MetricTwins), as on a page, whose program sees no fonts of the system.
/// </summary>
public static class EngineFonts
{
    /// <summary>A family of the shelf: its folder under Fonts/ and its files there, null for a style it does not have.</summary>
    sealed record ShelfFamily(string Family, string Folder, string? Regular, string? Bold, string? Italic, string? BoldItalic)
    {
        /// <summary>The family's faces with their files' paths under Fonts/ ("MorrowSans/MorrowSans-Bold.ttf").</summary>
        public IEnumerable<(bool Bold, bool Italic, string File)> Faces()
        {
            if (Regular != null) yield return (false, false, Folder + "/" + Regular);
            if (Bold != null) yield return (true, false, Folder + "/" + Bold);
            if (Italic != null) yield return (false, true, Folder + "/" + Italic);
            if (BoldItalic != null) yield return (true, true, Folder + "/" + BoldItalic);
        }
    }

    /// <summary>
    /// The shelf's families with their folder under Fonts/ and their files: regular, bold, italic, bold italic, null for a style the
    /// family does not have. First the metric twins of Office's default and theme fonts, of the fonts every Windows brings and of the
    /// fonts the engine falls back to, Aptos, Calibri, Cambria, Arial, Times New Roman, Segoe UI, Symbol and Wingdings among them, each
    /// the first twin of its family (Fonts.MetricTwins, of open-metric-fonts and Compatifont; the rows made by a script from the font
    /// files, as Fonts/README.md lists them), then six of Google Fonts' most used families.
    /// </summary>
    static readonly ShelfFamily[] Families =
    [
        new("Morrow Sans", "MorrowSans", "MorrowSans.ttf", "MorrowSans-Bold.ttf", "MorrowSans-Italic.ttf", "MorrowSans-BoldItalic.ttf"),
        new("Morrow Sans Display", "MorrowSans", "MorrowSansDisplay.ttf", "MorrowSansDisplay-Bold.ttf", "MorrowSansDisplay-Italic.ttf", "MorrowSansDisplay-BoldItalic.ttf"),
        new("Celeborn CF", "CelebornCF", "CelebornCF-Regular.ttf", "CelebornCF-Bold.ttf", "CelebornCF-Italic.ttf", "CelebornCF-BoldItalic.ttf"),
        new("Vernier Light", "Vernier", "Vernier-Light.ttf", null, "Vernier-LightItalic.ttf", null),
        new("Caladea CF", "CaladeaCF", "CaladeaCF-Regular.ttf", "CaladeaCF-Bold.ttf", "CaladeaCF-Italic.ttf", "CaladeaCF-BoldItalic.ttf"),
        new("Caladea Math CF", "CaladeaMathCF", "CaladeaMathCF-Regular.ttf", null, null, null),
        new("Arimo CF", "ArimoCF", "ArimoCF-Regular.ttf", "ArimoCF-Bold.ttf", "ArimoCF-Italic.ttf", "ArimoCF-BoldItalic.ttf"),
        new("Aerie Black", "AerieBlack", "Aerie-Black.ttf", null, null, null),
        new("Arimo Narrow CF", "ArimoNarrowCF", "ArimoNarrowCF-Regular.ttf", "ArimoNarrowCF-Bold.ttf", "ArimoNarrowCF-Italic.ttf", "ArimoNarrowCF-BoldItalic.ttf"),
        new("Tinos CF", "TinosCF", "TinosCF-Regular.ttf", "TinosCF-Bold.ttf", "TinosCF-Italic.ttf", "TinosCF-BoldItalic.ttf"),
        new("Curunír CF", "CurunirCF", "CurunirCF-Regular.ttf", "CurunirCF-Bold.ttf", "CurunirCF-Italic.ttf", "CurunirCF-BoldItalic.ttf"),
        new("Gelasio CF", "GelasioCF", "GelasioCF-Regular.ttf", "GelasioCF-Bold.ttf", "GelasioCF-Italic.ttf", "GelasioCF-BoldItalic.ttf"),
        new("Glade", "Glade", "Glade.ttf", "Glade-Bold.ttf", "Glade-Italic.ttf", "Glade-BoldItalic.ttf"),
        new("Tamarack", "Tamarack", "Tamarack.ttf", "Tamarack-Bold.ttf", null, null),
        new("Mangonel", "Mangonel", "Mangonel.ttf", "Mangonel-Bold.ttf", "Mangonel-Italic.ttf", "Mangonel-BoldItalic.ttf"),
        new("Casement", "Casement", "Casement.ttf", "Casement-Bold.ttf", "Casement-Italic.ttf", "Casement-BoldItalic.ttf"),
        new("Balm Mono", "BalmMono", "BalmMono.ttf", "BalmMono-Bold.ttf", "BalmMono-Italic.ttf", "BalmMono-BoldItalic.ttf"),
        new("Comic Relief CF", "ComicReliefCF", "ComicReliefCF-Regular.ttf", "ComicReliefCF-Bold.ttf", "ComicReliefCF-Italic.ttf", "ComicReliefCF-BoldItalic.ttf"),
        new("Anvil", "Anvil", "Anvil.ttf", null, null, null),
        new("Zenith", "Zenith", "Zenith-Regular.ttf", "Zenith-Bold.ttf", "Zenith-Italic.ttf", "Zenith-BoldItalic.ttf"),
        new("Colines", "Colines", "Colines.ttf", "Colines-Bold.ttf", "Colines-Italic.ttf", null),
        new("Compass", "Compass", "Compass.ttf", "Compass-Bold.ttf", "Compass-Italic.ttf", "Compass-BoldItalic.ttf"),
        new("Rill", "Rill", "Rill.ttf", "Rill-Bold.ttf", "Rill-Italic.ttf", "Rill-BoldItalic.ttf"),
        new("Leyden Book", "Leyden", "Leyden-Book.ttf", null, "Leyden-BookItalic.ttf", null),
        new("Leyden Medium", "Leyden", "Leyden-Medium.ttf", null, "Leyden-MediumItalic.ttf", null),
        new("Lintel", "Lintel", "Lintel.ttf", "Lintel-Bold.ttf", "Lintel-Italic.ttf", "Lintel-BoldItalic.ttf"),
        new("Fidela", "Fidela", "Fidela.ttf", "Fidela-Bold.ttf", "Fidela-Italic.ttf", "Fidela-BoldItalic.ttf"),
        new("Hornbook", "Hornbook", "Hornbook.ttf", "Hornbook-Bold.ttf", "Hornbook-Italic.ttf", "Hornbook-BoldItalic.ttf"),
        new("Taper", "Taper", "Taper.ttf", "Taper-Bold.ttf", "Taper-Italic.ttf", "Taper-BoldItalic.ttf"),
        new("Quarry", "Quarry", "Quarry.ttf", "Quarry-Bold.ttf", "Quarry-Italic.ttf", "Quarry-BoldItalic.ttf"),
        new("Loggia", "Loggia", "Loggia-Roman.ttf", "Loggia-Bold.ttf", "Loggia-Italic.ttf", "Loggia-BoldItalic.ttf"),
        new("Countersign", "Countersign", "CountersignMT.ttf", null, null, null),
        new("Shearwater", "Shearwater", "Shearwater-Regular.ttf", null, null, null),
        new("Shearwater 2", "Shearwater2", "Shearwater2.ttf", null, null, null),
        new("Shearwater 3", "Shearwater3", "Shearwater3.ttf", null, null, null),
        new("Skein", "Skein", "Skein.ttf", null, null, null),
        new("Casement Signs", "CasementSigns", "CasementSigns.ttf", null, null, null),
        new("Plinth", "Plinth", "Plinth.ttf", null, null, null),
        new("Roboto", "Roboto", "Roboto-Regular.ttf", "Roboto-Bold.ttf", "Roboto-Italic.ttf", "Roboto-BoldItalic.ttf"),
        new("Open Sans", "OpenSans", "OpenSans-Regular.ttf", "OpenSans-Bold.ttf", "OpenSans-Italic.ttf", "OpenSans-BoldItalic.ttf"),
        new("Lato", "Lato", "Lato-Regular.ttf", "Lato-Bold.ttf", "Lato-Italic.ttf", "Lato-BoldItalic.ttf"),
        new("Montserrat", "Montserrat", "Montserrat-Regular.ttf", "Montserrat-Bold.ttf", "Montserrat-Italic.ttf", "Montserrat-BoldItalic.ttf"),
        new("Lora", "Lora", "Lora-Regular.ttf", "Lora-Bold.ttf", "Lora-Italic.ttf", "Lora-BoldItalic.ttf"),
        new("Playfair Display", "PlayfairDisplay", "PlayfairDisplay-Regular.ttf", "PlayfairDisplay-Bold.ttf", "PlayfairDisplay-Italic.ttf", "PlayfairDisplay-BoldItalic.ttf"),
    ];

    /// <summary>
    /// The families the engine asks for by itself, whatever a document names: the math font of its equations and the font of the symbols
    /// a text font lacks (Equations.Equation.MathFont, Docx.Layout.RunStyles.Fallback). A page fetches their twins once it is up (see
    /// Prepare), as a font that is not there when the engine first asks for it stays missing.
    /// </summary>
    public static readonly IReadOnlyList<string> Standing = ["Cambria Math", "Segoe UI Symbol"];

    /// <summary>The editor's own faces: Inter's and the shelf's.</summary>
    static readonly FontFace[] Own =
    [
        Face("Inter", false, "Inter-Regular.ttf"),
        Face("Inter", true, "Inter-Bold.ttf"),
        Face("Inter SemiBold", false, "Inter-SemiBold.ttf"),
        Face("Inter Medium", false, "Inter-Medium.ttf"),
        Face("Inter Light", false, "Inter-Light.ttf"),
        .. (from family in Families
            from face in family.Faces()
            select new FontFace(family.Family, face.Bold, face.Italic, "fonts/" + face.File, System: false) { Embedded = new Lazy<byte[]?>(() => Bytes(face.File)) }),
    ];

    public static FontLocator Locator { get; } = FontLocator.Default.With(Own);

    /// <summary>
    /// The faces of the editor's own fonts a document sets text in and the machine does not have, with their files, to embed in it (see
    /// WordDocument.EmbedFonts), so that Word shows it in them too; those whose files are not at hand left out.
    /// </summary>
    public static IReadOnlyList<EmbeddedFace> Embeddable(IEnumerable<string> families)
    {
        var wanted = families.Where(family => !FontLocator.Default.IsInstalled(family)).ToHashSet(StringComparer.OrdinalIgnoreCase);
        return [.. Own.Where(face => wanted.Contains(face.Family)).Select(face => face.Embedded?.Value is { Length: > 0 } data ? new EmbeddedFace(face.Family, face.Bold, face.Italic, data) : null).OfType<EmbeddedFace>()];
    }

    /// <summary>
    /// How a page fetches a font file of the shelf by its path under Fonts ("GelasioCF/GelasioCF-Bold.ttf"), null where it is missing; null
    /// where the files lie beside the program, which reads them when it first needs them.
    /// </summary>
    public static Func<string, Task<byte[]?>>? Fetch { get; set; }

    /// <summary>
    /// Makes the shelf's fonts of these families ready before a document sets text in them, or those of their twins where the machine
    /// lacks them (the first twin the shelf has, as the engine takes it): a page fetches them (see Fetch), as the engine reads a font
    /// when it lays text out, which a page cannot wait for. A font that does not come stays missing, its text in another; families
    /// the machine has, and families not on the shelf, need nothing.
    /// </summary>
    public static Task Prepare(IEnumerable<string> families)
    {
        if (Fetch is not { } fetch)
            return Task.CompletedTask;
        var wanted = families
            .Where(family => !FontLocator.Default.IsInstalled(family))
            .Select(family => OnShelf(family) ?? MetricTwins.Of(family).Select(twin => OnShelf(twin.Family)).FirstOrDefault(found => found != null))
            .OfType<ShelfFamily>()
            .Where(family => !FontLocator.Default.IsInstalled(family.Family))
            .Distinct();
        return Task.WhenAll(wanted.SelectMany(family => family.Faces().Select(face => Fetched(face.File, fetch))));
    }

    static ShelfFamily? OnShelf(string family) => Families.FirstOrDefault(f => f.Family.Equals(family, StringComparison.OrdinalIgnoreCase));

    /// <summary>The fetches of the shelf's files (see Prepare), one a file, and the files fetched.</summary>
    static readonly ConcurrentDictionary<string, Task> fetching = new();
    static readonly ConcurrentDictionary<string, byte[]> fetched = new();

    static Task Fetched(string file, Func<string, Task<byte[]?>> fetch) => fetching.GetOrAdd(file, async path =>
    {
        try
        {
            if (await fetch(path) is { } bytes)
                fetched[path] = bytes;
        }
        catch (Exception e) when (e is HttpRequestException or TaskCanceledException or IOException)
        {
        }
    });

    /// <summary>A file of the shelf: as fetched, else beside the program; null where it is neither.</summary>
    static byte[]? Bytes(string file)
    {
        if (fetched.TryGetValue(file, out var bytes))
            return bytes;
        var path = Path.Combine(AppContext.BaseDirectory, "Fonts", file);
        return File.Exists(path) ? File.ReadAllBytes(path) : null;
    }

    static FontFace Face(string family, bool bold, string file)
    {
        var uri = new Uri("avares://Avalonia.Fonts.Inter/Assets/" + file);
        return new FontFace(family, bold, false, uri.ToString(), System: false)
        {
            Embedded = new Lazy<byte[]?>(() =>
            {
                using var source = AssetLoader.Open(uri);
                using var bytes = new MemoryStream();
                source.CopyTo(bytes);
                return bytes.ToArray();
            }),
        };
    }
}
