namespace FreeSlate.Fonts;

/// <summary>
/// A face's metrics as its font file states them, in its units: the hhea line metrics, the OS/2 typographic ones and whether
/// the font uses them (USE_TYPO_METRICS), its win ascent and descent, the post table's underline (its position negative below
/// the baseline), the OS/2 strikeout, subscript and superscript, cap height (0 where the font states none) and average width.
/// </summary>
public sealed record FontMetrics(int UnitsPerEm, int HheaAscender, int HheaDescender, int HheaLineGap, int TypoAscender, int TypoDescender,
    int TypoLineGap, bool UseTypoMetrics, int WinAscent, int WinDescent, int UnderlinePosition, int UnderlineThickness, int StrikeoutPosition,
    int StrikeoutSize, int SubscriptSize, int SubscriptOffset, int SuperscriptSize, int SuperscriptOffset, int CapHeight, int AverageWidth);

/// <summary>
/// A free family made to the widths of an Office font, which stands in for it where the machine lacks it (see MetricTwins).
/// </summary>
/// <param name="Family">The twin's family, as its files name it.</param>
/// <param name="DeviceLines">Whether its VDMX table, the heights of its lines on GDI's devices size by size, is the original's.</param>
/// <param name="Without">
/// The ligature features (liga, clig, calt, dlig, hlig, separated by spaces) it has for Latin text and the original does not, which
/// its text is shaped without: Georgia has no fi ligature, Gelasio has one, narrower than f and i.
/// </param>
/// <param name="OpenType">
/// Whether the original is a variable or PostScript font and the twin a static TrueType one (Bahnschrift, Sitka): PowerPoint kerns
/// such an original from GPOS and a static TrueType font only from a kern table, so the twin is laid out as the original would be.
/// </param>
public sealed record MetricTwin(string Family, bool DeviceLines = false, string? Without = null, bool OpenType = false);

/// <summary>
/// Free fonts made to the widths of Office's (metric twins). Where the machine lacks a family, the first of its twins that is
/// there stands in for it with the original's metrics (catalog: engine.fonts). They come from two projects, per family the one
/// that came closer when both were laid out beside the originals (Windows 11's fonts and Office's cloud fonts of 2026-12-19):
/// Compatifont for Arial, Arial Narrow, Times New Roman, Courier New, Calibri, Cambria, Cambria Math, Georgia and Comic Sans MS
/// (Arimo CF, Arimo Narrow CF, Tinos CF, Curunír CF, Celeborn CF, Caladea CF, Caladea Math CF, Gelasio CF, Comic Relief CF),
/// open-metric-fonts for the others, among them Aptos and its weights (Morrow Sans), Segoe UI (Casement), Calibri Light (Vernier
/// Light), Verdana, Tahoma, Trebuchet MS, Consolas, the fonts of Office's themes and Symbol, Wingdings and Webdings at the
/// originals' code points. Both make every glyph as wide as the original's (240 faces, 268,681 characters: no advance differs)
/// and give the pairs of the original's kern table their values (1,009,808 pairs, 51 differ), so text kerned by it, as PowerPoint
/// kerns, breaks its lines alike. The twins of before, Carlito, Caladea, Gelasio, Arimo, Tinos and Cousine, have no kern table
/// and broke slides' lines elsewhere, Caladea Word's too; they still stand in, last, where a system brings only them.
/// <para>
/// A twin's line metrics, underline, strikeout, subscripts and superscripts are the original's here, as its font file states
/// them. What else sets a twin apart from its original the engine evens out (Text.FontData): it shapes a twin without the
/// ligatures the original lacks (MetricTwin.Without), lays a static twin of a variable font out as that one (OpenType) and
/// counts a twin's blank as no glyph: both projects keep a character the original draws and no free font does at its width,
/// without ink (1,466 of open-metric-fonts' 163,875 characters, most in the private use area; 4,041 of Compatifont's 159,708,
/// Armenian in Arimo CF and Tinos CF among them, and 1,980 more missing), which another font then draws.
/// </para>
/// <para>
/// Measured with a document and a deck per family in the styles the machine has and six or seven sizes, laid out with the
/// originals and with the twins alone: 379 of 385 files place every character alike. The others break their lines alike:
/// Cambria's twin lacks the kerning of T before ä and shapes ä otherwise (up to 0.84 pt within a line, 2 px on a slide),
/// Calibri's GPOS kerning differs in a few pairs (up to 0.66 pt), equations in Caladea Math CF stand up to 1.3 pt higher or
/// lower.
/// </para>
/// <para>
/// Bahnschrift's widths and weights and Sitka's sizes, the named instances of their variable fonts, are here by the name
/// open-metric-fonts gives their twin, which keeps its own metrics, the instance's. Measured beside the instances (50 faces,
/// 39,900 characters; a document and a deck per family): 94 of 96 files place every character alike; nine advances of Sitka
/// Display Semibold are a unit of 2250 wider than the instance's as Windows rounds it, up to 0.25 pt within a line. Families
/// whose originals were not at hand (Office's cloud fonts that were not loaded: Aptos SemiBold, Bierstadt, Georgia Pro and
/// others) are here by that name too, unmeasured, as is a face the machine did not have (Aptos Display's bold italic); their
/// twins keep their own metrics, which were the original's in every face of open-metric-fonts that was measured. A name of
/// more than 31 characters is here as GDI cuts it too, which is how Word lists it (Bahnschrift SemiBold SemiConden).
/// </para>
/// </summary>
public static partial class MetricTwins
{
    /// <summary>The twins of an Office family, the best first; none for other families.</summary>
    public static IReadOnlyList<MetricTwin> Of(string family) => Originals.TryGetValue(family, out var original) ? original.Twins : [];

    /// <summary>
    /// The metrics of an Office family's face in this style, which its twin takes when it stands in for that face; null where the
    /// family has no such face or was not measured.
    /// </summary>
    public static FontMetrics? Metrics(string family, bool bold, bool italic) =>
        Originals.TryGetValue(family, out var original) ? original.Faces?[(bold ? 1 : 0) + (italic ? 2 : 0)] : null;

    /// <summary>The Office family a twin is made to, for a file that is to name that; null for a font that is no twin.</summary>
    public static string? OriginalOf(string twin) => Originals.FirstOrDefault(o => o.Value.Twins.Any(t => string.Equals(t.Family, twin, StringComparison.OrdinalIgnoreCase))).Key;

    /// <summary>The Office families that have twins.</summary>
    public static IEnumerable<string> Families => Originals.Keys;

    /// <summary>An original's twins and its faces' metrics (regular, bold, italic, bold italic).</summary>
    sealed record Original(MetricTwin[] Twins, FontMetrics?[]? Faces = null);
}
