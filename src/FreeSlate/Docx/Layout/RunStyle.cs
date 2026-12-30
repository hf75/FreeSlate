using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Text;

namespace FreeSlate.Docx.Layout;

/// <summary>
/// Character formatting ready for layout and drawing: the font file, the size in points, the shaping features and
/// the decorations (catalog: run.basic, run.decoration, run.spacing).
/// </summary>
public sealed record RunStyle(
    ResolvedFont Font,
    double Size,
    RgbColor Color,
    IReadOnlyList<string> Features,
    bool Bold,
    bool Italic)
{
    /// <summary>Whether the text is a note's mark, in the text or at the note's start (w:footnoteReference, w:footnoteRef).</summary>
    public bool NoteMark { get; init; }

    public string? Underline { get; init; }
    public RgbColor? UnderlineColor { get; init; }

    /// <summary>The line above the text, which only OpenDocument texts have, by the names of underlines; null for none. Its color where it is not the text's.</summary>
    public string? Overline { get; init; }
    public RgbColor? OverlineColor { get; init; }

    /// <summary>The w:r the style is a run's (<see cref="RunFormat.Source"/>), which Word's PDF writes as one with a like run after it.</summary>
    public (string Properties, string? PropertiesRevision, string? Revision)? Source { get; init; }

    /// <summary>The character style of the run (w:rStyle), which STYLEREF looks for on a page.</summary>
    public string? CharacterStyle { get; init; }
    public bool Strike { get; init; }
    public bool DoubleStrike { get; init; }

    /// <summary>
    /// Emboss, imprint, outline (hollow letters) and shadow (w:emboss, w:imprint, w:outline, w:shadow; catalog:
    /// run.decoration), which Word draws as copies of the text.
    /// </summary>
    public bool Emboss { get; init; }
    public bool Imprint { get; init; }
    public bool Hollow { get; init; }
    public bool Shadow { get; init; }

    /// <summary>The border around the run's text (w:bdr) where one shows, or null.</summary>
    public BorderLine? Border { get; init; }

    public bool Hidden { get; init; }
    public RgbColor? Highlight { get; init; }

    /// <summary>Whether the text's color is automatic (w:color auto or none), which dark shading turns white.</summary>
    public bool AutoColor { get; init; }

    /// <summary>The tracked change and the tracked formatting change of the run in the markup view (catalog: review.revisions), or null.</summary>
    public RevisionMark? Revision { get; init; }
    public FormatChange? Change { get; init; }
    public RgbColor? Shading { get; init; }

    /// <summary>How far the baseline is raised (points; negative lowers it): w:position and super/subscript.</summary>
    public double Raise { get; init; }

    /// <summary>
    /// For super- and subscripts the size of the text they belong to and the part of <see cref="Raise"/> they add: they
    /// stand within the line that size makes (measured with docx/local/raised: unlike w:position, they make no line
    /// higher).
    /// </summary>
    public double? ScriptBase { get; init; }
    public double ScriptShift { get; init; }

    /// <summary>Extra space after every character in points (w:spacing).</summary>
    public double Spacing { get; init; }

    /// <summary>Horizontal scale (w:w), 1 = 100 %.</summary>
    public double Scale { get; init; } = 1;

    /// <summary>
    /// How much wider or narrower than drawn the letters are laid out: in OpenDocument texts made for a printer's raster as wide as
    /// letters of whole dots are (see <see cref="LayoutProfile.Coarse"/>).
    /// </summary>
    public double Raster { get; init; } = 1;

    /// <summary>The width the text is fit to (w:fitText) in points and the id of the runs fit together, or null.</summary>
    public double? FitText { get; init; }
    public string? FitTextId { get; init; }

    public bool Caps { get; init; }
    public bool SmallCaps { get; init; }
    public string? Language { get; init; }

    /// <summary>A right-to-left run (w:rtl, or inside a w:dir embedding): its neutral characters read right to left.</summary>
    public bool RightToLeft { get; init; }

    /// <summary>The direction a w:bdo around the run forces on it ("rtl", "ltr"), or null.</summary>
    public string? Override { get; init; }

    /// <summary>Whether the run is inside a left-to-right embedding (w:dir ltr), which reads left to right as a whole.</summary>
    public bool LeftToRightEmbedding { get; init; }

    /// <summary>
    /// Kerning from the font's kern table instead of GPOS (documents before Word 2010), every pair of it, Cyrillic,
    /// Greek and characters outside the ANSI code pages too (catalog: settings.compatibility).
    /// </summary>
    public bool LegacyKerning { get; init; }

    /// <summary>The size kerning begins at (w:kern), null where the run is not kerned.</summary>
    public double? KernFrom { get; init; }

    /// <summary>The East Asian emphasis mark of every character (w:em: dot, comma, circle, underDot), or null.</summary>
    public string? Emphasis { get; init; }

    /// <summary>Text effects as DrawingML (catalog: run.textEffects): glow, shadow and reflection, the outline and the fill.</summary>
    public XElement? Effects { get; init; }
    public XElement? Outline { get; init; }
    public XElement? TextFill { get; init; }

    /// <summary>The 3D scene and body of the text (a:scene3d, a:sp3d), drawn as PowerPoint draws 3D text, or null.</summary>
    public (XElement Scene, XElement Shape)? Solid { get; init; }

    /// <summary>How the document takes line heights from fonts (its compatibility options).</summary>
    public LineHeights LineHeights { get; init; }

    /// <summary>The line metrics Word takes from the font, in points (<see cref="WordFonts.LineMetrics"/>).</summary>
    public (double Above, double Below) Metrics => Lines ?? WordFonts.LineMetrics(Font.Data, Size, LineHeights);

    /// <summary>
    /// The metrics where they are not the font's: those of the font asked for where another stands in for a letter it lacks in an OpenDocument
    /// text (measured with LibreOffice, whose lines go by the first font alone), or what the text says itself.
    /// </summary>
    public (double Above, double Below)? Lines { get; init; }

    /// <summary>
    /// Whether text of this style and another is shaped together, kerned across them: the same font, size, features
    /// and spacing, whatever their colors, decorations or revision ids (measured with docx/local/kr-15, kr-12: pairs of
    /// Times New Roman and Aptos kerned across runs of one letter each, also of other w:rsidR and red and black; not
    /// across runs of 12 and 9 pt or of regular and bold).
    /// </summary>
    public bool ShapesWith(RunStyle other) =>
        ReferenceEquals(this, other)
        || Font == other.Font && Size == other.Size && Bold == other.Bold && Italic == other.Italic && Features.SequenceEqual(other.Features)
           && Spacing == other.Spacing && Scale == other.Scale && Raster == other.Raster && Raise == other.Raise && ScriptBase == other.ScriptBase
           && ScriptShift == other.ScriptShift && Caps == other.Caps && SmallCaps == other.SmallCaps && Language == other.Language
           && RightToLeft == other.RightToLeft && Override == other.Override && LeftToRightEmbedding == other.LeftToRightEmbedding
           && LegacyKerning == other.LegacyKerning
           && KernFrom == other.KernFrom && FitText == other.FitText && FitTextId == other.FitTextId && Hidden == other.Hidden
           && Border == other.Border && LineHeights == other.LineHeights && Emphasis == other.Emphasis;
}

/// <summary>
/// How a document takes line heights from fonts (catalog: settings.compatibility): as Word does, without the fonts'
/// line gaps (w:noLeading), or as WordPerfect 5 did (w:suppressTopSpacingWP); Word follows the options before Word
/// 2013 only.
/// </summary>
public enum LineHeights
{
    Word, NoLeading, WordPerfect,

    /// <summary>Those of OpenDocument texts (see <see cref="WordFonts.OpenMetrics"/>), with or without the fonts' line gaps, on a fine raster or a printer's.</summary>
    Open, OpenNoLeading, OpenCoarse, OpenCoarseNoLeading,
}

/// <summary>What Word takes from fonts (catalog: engine.fonts, engine.lineLayout); every rule measured against Word.</summary>
public static class WordFonts
{
    /// <summary>The ascent of a font's glyphs above the baseline in em, without the line gap (as <see cref="LineMetrics"/> takes it).</summary>
    public static double Ascent(FontData font) =>
        font.EastAsian ? font.WinAscent + EastAsianExtra(font)
        : font.Typo is { Use: true } typo ? typo.Ascender : font.WinAscent;

    /// <summary>
    /// The part of a line above and below the baseline as OpenDocument texts have it (measured with LibreOffice: 60 fonts at 20 pt,
    /// five of them at twelve sizes from 8 to 24 pt on both rasters, all to the twip): the font's hhea ascender, descender and line
    /// gap, or its OS/2 typo metrics where it sets USE_TYPO_METRICS, each in whole dots of the raster for letters of whole dots; the
    /// two together, the first and the gap then in whole twips, the gap above the letters. On slides the line is as high as the two
    /// together or as each in whole hundredths of a millimeter, whichever is more (six fonts at 89 sizes from 4 to 48 pt, all to the hundredth).
    /// </summary>
    /// <param name="units">The units of an inch heights are whole numbers of: twips in texts, hundredths of a millimeter (2540) in shapes on slides and sheets.</param>
    public static (double Above, double Below) OpenMetrics(FontData font, double size, int raster, bool leading, int units = 1440)
    {
        var (ascent, descent, gap) = font.Hhea;
        if (font.Typo is { Use: true } typo && typo.Ascender + typo.Descender != 0)
            (ascent, descent, gap) = (typo.Ascender, typo.Descender, typo.LineGap);
        else if (ascent + descent == 0)
            (ascent, descent, gap) = (font.WinAscent, font.WinDescent, 0);
        var letters = OpenDots(size, raster, units);
        double Dots(double share) => Math.Round(share * letters, MidpointRounding.AwayFromZero);
        double Whole(double dots) => Math.Round(dots * units / raster, MidpointRounding.AwayFromZero);
        var (up, whole) = (Whole(Dots(ascent)), Whole(Dots(ascent) + Dots(descent)));
        if (units != 1440)
            whole = Math.Max(whole, up + Whole(Dots(descent)));
        return ((up + (leading ? Whole(Dots(gap)) : 0)) * 72 / units, (whole - up) * 72 / units);
    }

    /// <summary>
    /// How many dots of the raster an OpenDocument file's letters of a size are high: of the size in whole units (measured on slides with
    /// twenty sizes: 10.5 points are 370 hundredths of a millimeter and so 87 dots of 1/600 inch, not 88).
    /// </summary>
    public static double OpenDots(double size, int raster, int units) =>
        Math.Round(Math.Round(size * units / 72, MidpointRounding.AwayFromZero) * raster / units, MidpointRounding.AwayFromZero);

    /// <summary>What Word adds above and below an East Asian font's win ascent and descent, in em: 15 % of their sum, rounded to the font's units.</summary>
    static double EastAsianExtra(FontData font) =>
        Math.Round(0.15 * (font.WinAscent + font.WinDescent) * font.UnitsPerEm, MidpointRounding.AwayFromZero) / font.UnitsPerEm;

    /// <summary>
    /// The part of a single-spaced line above and below the baseline in points (measured with 14 fonts, docx/local/lm-*):
    /// the line is as high as the font's hhea ascender, descender and line gap together; the baseline sits below the
    /// line gap and the ascent, both taken as DirectWrite takes them: the OS/2 typo metrics when the font sets
    /// USE_TYPO_METRICS (Aptos, Gabriola, Bahnschrift, Cambria Math), else the win metrics, the line gap then being
    /// what the hhea line spacing has more than they (Arial's and Times New Roman's 0.03 to 0.04 em; Calibri's and
    /// Consolas' hhea gaps are already in their win metrics).
    /// </summary>
    /// <param name="heights">
    /// Without line gaps (w:noLeading) the line gap Word adds to the win metrics drops out (measured with
    /// docx/local/c3-lines12: Arial and Times New Roman 11 pt lines 12.29 and 12.18 pt high, Calibri, Cambria, Segoe UI,
    /// Aptos and Courier New unchanged); as WordPerfect did (w:suppressTopSpacingWP) a line is the font's size high and
    /// 2 pt more where the font is not of fixed pitch, its descent below the baseline (measured with
    /// docx/local/c3-lines12: 13 pt for 11 pt Arial, Times New Roman, Calibri, Cambria, Segoe UI and Aptos, 22 pt for
    /// 20 pt Arial, 11 pt for 11 pt Courier New).
    /// </param>
    public static (double Above, double Below) LineMetrics(FontData font, double size, LineHeights heights = LineHeights.Word)
    {
        if (heights >= LineHeights.Open)
            return OpenMetrics(font, size, heights is LineHeights.OpenCoarse or LineHeights.OpenCoarseNoLeading ? 600 : 8640, heights is LineHeights.Open or LineHeights.OpenCoarse);
        if (heights == LineHeights.WordPerfect)
        {
            var descent = font.Typo is { Use: true } t ? t.Descender : font.WinDescent;
            var line = size + (font.FixedPitch ? 0 : 2);
            return (line - descent * size, descent * size);
        }
        // East Asian fonts are their win ascent and descent high and 15 % of that more above and below, each rounded
        // to the font's units, their hhea line gaps left out (measured with docx/local/ea-lines and ea-pitch: 13 lines
        // of MS Mincho, MS Gothic, SimSun, PMingLiU, Batang, Yu Mincho, Meiryo, Malgun Gothic and Microsoft YaHei at
        // 10.5, 12 and 16 pt, within 0.003 em: MS Mincho's 256 units make lines 1.296875 em high, not 1.3).
        if (font.EastAsian)
        {
            var extra = EastAsianExtra(font);
            return ((font.WinAscent + extra) * size, (font.WinDescent + extra) * size);
        }
        var (hheaAscent, hheaDescent, hheaGap) = font.Hhea;
        var total = hheaAscent + hheaDescent + hheaGap;
        double ascent, gap;
        if (font.Typo is { Use: true } typo)
        {
            ascent = typo.Ascender;
            gap = typo.LineGap;
            total = typo.Ascender + typo.Descender + typo.LineGap;
        }
        else
        {
            ascent = font.WinAscent;
            gap = heights == LineHeights.NoLeading ? 0 : Math.Max(0, total - (font.WinAscent + font.WinDescent));
            total = heights == LineHeights.NoLeading ? font.WinAscent + font.WinDescent : Math.Max(total, font.WinAscent + font.WinDescent);
        }
        var above = (gap + ascent) * size;
        return (above, total * size - above);
    }

    /// <summary>
    /// The OpenType features Word shapes a run with (catalog: run.openType): kerning from GPOS where the run's size
    /// reaches its w:kern threshold (no w:kern, no kerning; measured with docx/local/lm-*), ligatures and contextual
    /// alternates only where w14:ligatures asks for them.
    /// </summary>
    /// <param name="legacy">
    /// A document in a compatibility mode before Word 2010 (14): no OpenType features (ligatures, alternates, number
    /// forms, stylistic sets), kerning only from the font's kern table (w:useAnsiKerningPairs; measured with Word-saved
    /// compatibility copies; docx/local/compat12-*: Aptos by its kern table).
    /// </param>
    /// <param name="kernTable">Whether the run kerns by the font's kern table, which the layout applies itself.</param>
    public static List<string> Features(RunFormat format, double size, bool legacy = false, bool kernTable = false)
    {
        var features = new List<string>();
        // Kerning by the kern table (see RunStyles.Style), and before Word 2010 always, the layout applies itself.
        var kern = format.Kern is { } threshold && threshold > 0 && size >= threshold && !legacy && !kernTable;
        features.Add(kern ? "kern" : "-kern");
        if (legacy)
        {
            features.AddRange(["-liga", "-clig", "-calt", "-hlig", "-dlig"]);
            return features;
        }
        var ligatures = format.Ligatures ?? "none";
        var standard = ligatures is "standard" or "standardContextual" or "standardHistorical" or "standardDiscretional"
            or "standardContextualHistorical" or "standardContextualDiscretional" or "standardHistoricalDiscretional" or "all";
        var contextual = ligatures.Contains("ontextual", StringComparison.Ordinal) || ligatures == "all";
        var historical = ligatures.Contains("istorical", StringComparison.Ordinal) || ligatures == "all";
        var discretional = ligatures.Contains("iscretional", StringComparison.Ordinal) || ligatures == "all";
        features.Add(standard ? "liga" : "-liga");
        features.Add(standard ? "clig" : "-clig");
        features.Add(contextual || format.ContextualAlternates == true ? "calt" : "-calt");
        features.Add(historical ? "hlig" : "-hlig");
        features.Add(discretional ? "dlig" : "-dlig");
        // Number forms and spacing replace the font's default digits; stylistic sets their glyphs.
        switch (format.NumberForm)
        {
            case "lining": features.Add("lnum"); break;
            case "oldStyle": features.Add("onum"); break;
        }
        switch (format.NumberSpacing)
        {
            case "proportional": features.Add("pnum"); break;
            case "tabular": features.Add("tnum"); break;
        }
        foreach (var set in format.StylisticSets ?? [])
            features.Add($"ss{set:00}");
        return features;
    }

    /// <summary>The highlight colors of w:highlight (ST_HighlightColor).</summary>
    public static RgbColor? Highlight(string? name) => name switch
    {
        "yellow" => RgbColor.FromHex("FFFF00"),
        "green" => RgbColor.FromHex("00FF00"),
        "cyan" => RgbColor.FromHex("00FFFF"),
        "magenta" => RgbColor.FromHex("FF00FF"),
        "blue" => RgbColor.FromHex("0000FF"),
        "red" => RgbColor.FromHex("FF0000"),
        "darkBlue" => RgbColor.FromHex("000080"),
        "darkCyan" => RgbColor.FromHex("008080"),
        "darkGreen" => RgbColor.FromHex("008000"),
        "darkMagenta" => RgbColor.FromHex("800080"),
        "darkRed" => RgbColor.FromHex("800000"),
        "darkYellow" => RgbColor.FromHex("808000"),
        "darkGray" => RgbColor.FromHex("808080"),
        "lightGray" => RgbColor.FromHex("C0C0C0"),
        "black" => RgbColor.FromHex("000000"),
        "white" => RgbColor.FromHex("FFFFFF"),
        _ => null,
    };
}
