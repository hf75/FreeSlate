using FreeSlate.Drawing;

namespace FreeSlate.Text;

/// <summary>Resolved character formatting of a run. Sizes and spacing in points.</summary>
public sealed record TextStyle(
    ResolvedFont Font,
    double Size,
    RgbColor Color,
    bool Bold = false,
    bool Italic = false,
    bool Kerning = true,
    double LetterSpacing = 0,
    string? Underline = null,
    string? Strike = null,
    double BaselineShift = 0,
    RgbColor? Highlight = null,
    bool AllCaps = false,
    System.Xml.Linq.XElement? Effects = null,
    TextLink? Link = null,
    Fill? Paint = null,
    Outline? Line = null,
    bool? RightToLeft = null,
    string? Language = null)
{
    /// <summary>The underline's own color (a:uLn's fill, else a:uFill); null follows the text.</summary>
    public RgbColor? UnderlineColor { get; init; }

    /// <summary>The underline's own width in points (a:uLn/@w); null takes the font's.</summary>
    public double? UnderlineWidth { get; init; }

    /// <summary>The underline's outline color (a:uLn's fill) and fill color (a:uFill); null: the text's color.</summary>
    public RgbColor? UnderlineLineColor { get; init; }
    public RgbColor? UnderlineFillColor { get; init; }

    /// <summary>The underline's own dash (a:uLn/a:prstDash); null follows the underline style.</summary>
    public string? UnderlineDash { get; init; }

    /// <summary>Every glyph stretched to stand from the baseline to the font's ascent (a:rPr normalizeH).</summary>
    public bool NormalizeHeight { get; init; }

    /// <summary>Digits stand upright in vertical text (a:rPr kumimoji).</summary>
    public bool UprightDigits { get; init; }

    /// <summary>The action run when the pointer enters the text during the show (a:hlinkMouseOver).</summary>
    public TextLink? HoverLink { get; init; }

    /// <summary>An object standing in the line in place of the run's one character (an equation, catalog: text.math).</summary>
    public IInlineObject? Inline { get; init; }

    /// <summary>
    /// A line break written as a character of a run's text rather than as a:br: it sizes the line it ends like the
    /// line's other characters (see TextLayout.BuildLine).
    /// </summary>
    public bool BreakInText { get; init; }

    /// <summary>
    /// Whether the run's glyphs advance as the font gives them, as Word lays out the text of its WordArt (measured with
    /// docx/local/wfw-noline: a title of 487.33 pt of advances stays on one line in boxes of 487.56 pt in textPlain and
    /// textWave1, which on PowerPoint's master units it overran), rather than each on PowerPoint's master units.
    /// </summary>
    public bool Unrounded { get; init; }

    /// <summary>
    /// Whether lines are as high as the font says, its gap between lines above the letters, as Excel lays out the text of its shapes, rather than 1.2 times its size as PowerPoint does it whatever
    /// the font (measured with eight fonts, in Excel's TextRange2.BoundHeight and in its PDF files: Segoe UI at 12 points makes lines of 15.96 points, Georgia of 13.63).
    /// </summary>
    public bool Natural { get; init; }

    /// <summary>
    /// Whether lines are as high as in the shapes of an OpenDocument file: the font's ascent and descent in whole dots of 1/600 inch,
    /// without the gap it wants between lines, in whole hundredths of a millimeter; closer lines keep a fifth of their height below the baseline,
    /// wider and exact ones all that is below it (measured with LibreOffice: eight fonts, spacings of 50 to 200 % and of 12 and 30 points,
    /// lines of several sizes; twelve sizes at twelve spacings to the hundredth).
    /// </summary>
    public bool OpenDocument { get; init; }

    /// <summary>Whether its letters are small capitals: capitals of four fifths of the size the text has.</summary>
    public bool SmallCapitals { get; init; }

    /// <summary>The color it would have if it led nowhere, which bullets before links have; null for text without a link.</summary>
    public RgbColor? Unlinked { get; init; }

    /// <summary>The size its lines go by where its letters are drawn smaller than that: small capitals, and raised and lowered letters in the shapes of an OpenDocument file; null where that is their own.</summary>
    public double? LineSize { get; init; }

    /// <summary>
    /// How many dots an inch has that the letters and lines of an OpenDocument file's shape are measured in: 600 on slides and in drawings, 8640 on sheets (measured with LibreOffice: three
    /// fonts in seventeen sizes there, all to the hundredth of a millimeter).
    /// </summary>
    public int Raster { get; init; } = Slides;

    /// <summary>See <see cref="Raster"/>.</summary>
    public const int Slides = 600, Sheets = 8640;

    /// <summary>
    /// Whether lines run through the middle of their letters' height instead of along their baselines, as those of East Asian vertical text do in
    /// PowerPoint (eaVert, mongolianVert): that middle divides a line as the baseline of a font would that reaches as far up as down, and the
    /// letters' own baseline lies <see cref="Middle"/> further on, on a whole pixel whatever its size (measured with eight fonts at 15 sizes of 12 to
    /// 60 pt, each of the 120 baselines on its pixel, and with four fonts at spacings of 70 to 200 %).
    /// </summary>
    public bool Central { get; init; }

    /// <summary>How much of a line at single spacing lies above the place its letters are lined up at: their baseline, or their middle (see <see cref="Central"/>).</summary>
    public double LineRatio => Central ? 0.5 : Font.Data.AscentRatio;

    /// <summary>
    /// How far above their baseline the middle of its letters' height lies in points: half of what Windows says they take more above it than below
    /// (usWinAscent, usWinDescent), to the nearest whole pixel.
    /// </summary>
    public double Middle => Math.Floor((Font.Data.WinAscent - Font.Data.WinDescent) / 2 * (LineSize ?? Size) * 96 / 72 + 0.5) * 72 / 96;

    /// <summary>
    /// Whether the lines of an OpenDocument file's shape are as high whatever their fonts are: 1.2 times the size, all of the size above
    /// the baseline (style:font-independent-line-spacing; measured with LibreOffice: six fonts at 18 points).
    /// </summary>
    public bool Even { get; init; }

    /// <summary>
    /// How much wider than the font has them its letters stand (1: as they are): in the shapes of an OpenDocument file the size is a whole
    /// number of dots (see <see cref="Raster"/>), and where a text may shrink to fit but has room at its own size, the average width is (measured with
    /// LibreOffice: four fonts in twenty-five sizes, right-aligned lines; six fonts in twenty sizes).
    /// </summary>
    public double Breadth { get; init; } = 1;

    /// <summary>See <see cref="Breadth"/>.</summary>
    public static double WholeBreadth(double size, int raster = Slides) => size * raster / 72 is > 1 and var dots ? Docx.Layout.WordFonts.OpenDots(size, raster, 2540) / dots : 1;

    /// <summary>
    /// See <see cref="Breadth"/>: that of the letters in the charts of such a file, which are as wide as those of a whole number of the screen's pixels, 96 to the inch, however high they are
    /// (measured with LibreOffice: thirty sizes in the names and numbers of axes, in titles and legends, on sheets, slides and in texts).
    /// </summary>
    public static double PixelBreadth(double size) => size > 0 ? Math.Max(1, Math.Round(size * 96 / 72, MidpointRounding.AwayFromZero)) * 72 / 96 / size : 1;

    /// <summary>See <see cref="Breadth"/>.</summary>
    public static double FittedBreadth(ResolvedFont font, double size, int raster = Slides)
    {
        var (average, dots) = (font.Data.AverageWidth, size * raster / 72);
        return average > 0 && dots > 1 ? Math.Max(1, Math.Round(average * Docx.Layout.WordFonts.OpenDots(size, raster, 2540))) / (average * dots) : 1;
    }

    /// <summary>An advance of the run's layout: on PowerPoint's master units, or as it is where the run is Unrounded.</summary>
    public double Rounded(double points) => Natural ? Units(points) : Unrounded ? points : FontData.MasterUnits(points);

    /// <summary>
    /// Kerning or letter spacing of the run's layout: as it is, also where advances are on PowerPoint's master units (measured by the pixels 2,900 letters stand on: Arial, Calibri,
    /// Times New Roman and Courier New at 10.5 to 20 points, spacings of -1 to 3 points in steps of a hundredth).
    /// </summary>
    public double Apart(double points) => Natural ? Units(points) : points;

    /// <summary>A length on Excel's units, 1/14400 inch (see Natural).</summary>
    public static double Units(double points) => Math.Round(points * 200, MidpointRounding.AwayFromZero) / 200;

    /// <summary>The advances of <paramref name="text"/>'s UTF-16 code units in points (FontData.LayoutAdvances, or as the font gives them where the run is Unrounded).</summary>
    public double[] Advances(string text, bool kerning)
    {
        if (!Unrounded)
            return Font.Data.LayoutAdvances(text, Size, kerning, LetterSpacing);
        var advances = Font.Data.Advances(text, kerning);
        for (var i = 0; i < advances.Length; i++)
            advances[i] = char.IsLowSurrogate(text[i]) ? 0 : (Natural ? Units(advances[i] * Size) : advances[i] * Size * Breadth) + LetterSpacing;
        return advances;
    }

    /// <summary>The width of <paramref name="text"/> in points (FontData.LayoutWidth, or as the font gives it where the run is Unrounded).</summary>
    public double Width(string text, bool kerning, bool spacing = true) => text.Length == 0 ? 0
        : !Unrounded ? Font.Data.LayoutWidth(text, Size, kerning, spacing ? LetterSpacing : 0)
        : Natural ? Advances(text, kerning).Sum() - (spacing ? 0 : LetterSpacing * text.Count(c => !char.IsLowSurrogate(c)))
        : Font.Data.Width(text, kerning) * Size * Breadth + (spacing ? LetterSpacing * text.Count(c => !char.IsLowSurrogate(c)) : 0);
}

/// <summary>An object laid out inside a line of text: its width and how far it reaches above and below the baseline (points).</summary>
public interface IInlineObject
{
    double Width { get; }
    double Ascent { get; }
    double Descent { get; }

    /// <summary>How the line the object stands in alone is aligned (l, ctr or r), whatever its paragraph says; null: as the paragraph is.</summary>
    string? Align => null;

    /// <summary>How much of its width is a space that counts for nothing at the end of a line.</summary>
    double Trailing => 0;

    /// <summary>Whether a line may end between it and another such object behind it; otherwise only where both together are longer than a line.</summary>
    bool Ends => false;

    /// <summary>What it is a piece of, the same for all its pieces: those in one line take as much room as all of them together. Null: of nothing.</summary>
    object? Whole => null;
}

/// <summary>A hyperlink of a run: a URL or slide anchor, a slide show action and a tooltip.</summary>
/// <summary>A hyperlink; Zoom: "first,last,return,duration" of a zoom object's slides (catalog: interactivity.zoom).</summary>
public sealed record TextLink(string? Href, string? Action, string? Tooltip, string? Zoom = null);

/// <summary>A piece of text with one style; Text "\n" is a line break (a:br).</summary>
public sealed record TextRun(string Text, TextStyle Style)
{
    /// <summary>
    /// The offset of its first character in its paragraph's own text (Pptx.SlideText), which its places carry (see
    /// PlacesItem); -1 where it has none.
    /// </summary>
    public int Source { get; init; } = -1;

    /// <summary>Whether all its characters stand for the one character at Source: a field's text, an equation.</summary>
    public bool Atomic { get; init; }

    /// <summary>
    /// In shapes of OpenDocument files the number of the link or field the run belongs to, the same for all its runs; 0 for text. Lines end before
    /// and behind such a one but not within it, unless it is longer than a whole line.
    /// </summary>
    public int Field { get; init; }

    /// <summary>Whether a line break behind a field of several lines counts for nothing.</summary>
    public bool Swallowed { get; init; }
}

/// <summary>Line spacing: a multiple of single spacing (1.0 = 100 %) or an exact height in points.</summary>
public readonly record struct LineSpacing(bool Exact, double Value)
{
    public static readonly LineSpacing Single = new(false, 1);

    /// <summary>Whether the paragraph asks for more than single spacing, whatever is left of it where its text shrinks, or the line holds nothing: such lines of an OpenDocument file's shapes lose what is over a whole hundredth of a millimeter.</summary>
    public bool Truncated { get; init; }

    /// <summary>A length in whole hundredths of a millimeter, as all heights in the shapes of OpenDocument files are.</summary>
    public static double Hundredths(double points) => Math.Round(points * 2540 / 72, MidpointRounding.AwayFromZero) * 72 / 2540;
}

/// <summary>Space before/after a paragraph: points, or a multiple of single spacing (1.2 × font size).</summary>
public readonly record struct ParagraphSpace(bool Percent, double Value)
{
    public static readonly ParagraphSpace None = new(false, 0);

    public double Points(double fontSize) => Percent ? Value * 1.2 * fontSize : Value;

    /// <summary>The space beside a line that is so high at single spacing.</summary>
    public double Of(double line) => Percent ? Value * line : Value;

    public ParagraphSpace Times(double share) => share == 1 ? this : this with { Value = Value * share };
}

/// <summary>A bullet: text in its own style, or a picture (data URI) with its width-to-height ratio.</summary>
public sealed record Bullet(string Text, TextStyle Style, string? Picture = null, double PictureAspect = 1)
{
    /// <summary>
    /// Picture bullets are 0.7 of the text's size high, whatever its font, and sit on the baseline (measured with
    /// PowerPoint's PDF: LibreOffice's tdf114913 in Calibri, Arial and Times New Roman at 14 to 44 pt, generated/lists
    /// in Aptos; a picture wider than the indent pushes the text on by its width, 0.7 of the size times its proportions).
    /// </summary>
    public double PictureHeight => Style.Size * 0.7;

    /// <summary>Whether the sign stands in the middle of its line's height, not on the baseline: in the shapes of OpenDocument files, but not their numbers.</summary>
    public bool Centered { get; init; }

    /// <summary>Whether it only takes its room: the label of a list for a paragraph that does not show one (OpenDocument files).</summary>
    public bool Unseen { get; init; }

    /// <summary>The letters behind it if a line goes through them, which then begins with the bullet; null without one.</summary>
    public TextStyle? Struck { get; init; }

    /// <summary>How much of the room between it and the text stands before it: 0 none, 1 all, so that it ends where the text begins.</summary>
    public double Share { get; init; }

    /// <summary>
    /// What follows Text in fonts or sizes of its own: a number in another script draws its punctuation in the text's
    /// font ("三" in MS Gothic, then "." in Aptos) or its Thai characters larger (see TextRenderer.NumberPieces).
    /// </summary>
    public IReadOnlyList<(string Text, TextStyle Style)> After { get; init; } = [];

    /// <summary>The widths of the pieces After in points.</summary>
    public IEnumerable<double> AfterWidths => After.Select(p => p.Style.Font.Data.LayoutWidth(p.Text, p.Style.Size, p.Style.Kerning));
}

public sealed class ParagraphInput
{
    public required List<TextRun> Runs { get; init; }

    /// <summary>Style of the paragraph mark; gives empty paragraphs their height.</summary>
    public required TextStyle EndStyle { get; init; }

    /// <summary>
    /// The paragraph mark as it weighs in where its last line's baseline sits (see LineMetrics): its own formatting
    /// (a:endParaRPr), else the last run's in its Latin font; null without runs.
    /// </summary>
    public TextStyle? MarkStyle { get; init; }

    /// <summary>l, ctr, r, just, justLow, dist, thaiDist.</summary>
    public string Align { get; init; } = "l";

    public double MarginLeft { get; init; }
    public double MarginRight { get; init; }
    public double Indent { get; init; }
    public LineSpacing Spacing { get; init; } = LineSpacing.Single;

    /// <summary>
    /// The spacing of its last line where that holds nothing, all of it or what stands behind its last break, in the shape of an OpenDocument file: what the
    /// paragraph says, not brought closer where the text shrinks; but single in the text's first paragraph unless a height is said (measured with LibreOffice: 706 boxes
    /// of two to four sizes, sixteen patterns of lines and seven spacings, and shares of 60 to 200 %). Null: as other lines'.
    /// </summary>
    public LineSpacing? Bare { get; init; }

    /// <summary>
    /// The letters of its list's sign where the paragraph of an OpenDocument file's shape is empty, else null: its line is as high as they are at
    /// least, whether the sign is shown or not (measured with LibreOffice).
    /// </summary>
    public TextStyle? Sign { get; init; }
    public ParagraphSpace SpaceBefore { get; init; } = ParagraphSpace.None;
    public ParagraphSpace SpaceAfter { get; init; } = ParagraphSpace.None;
    public Bullet? Bullet { get; init; }

    /// <summary>
    /// Where the label of a list and the words of the first line begin in the shape of an OpenDocument file, the words behind the label if
    /// that reaches further. Null: by the margin and the indent, as in PowerPoint, where words behind a label begin at the margin.
    /// </summary>
    public (double Label, double Words)? Begins { get; init; }
    public double DefaultTabSize { get; init; } = 72;

    /// <summary>
    /// What the default tab stops of a paragraph of an OpenDocument file's shape are counted from, where that is not its left margin; a
    /// hanging first line has no stop at the margin there (measured with LibreOffice).
    /// </summary>
    public double? StopsFrom { get; init; }

    /// <summary>
    /// The paragraph's tab stops (a:tabLst): positions in points from the text area's left edge with their alignment
    /// (l, ctr, r, dec), in ascending order; past the last one the default stops continue.
    /// </summary>
    public IReadOnlyList<(double Position, string Align)> TabStops { get; init; } = [];

    /// <summary>How runs of different sizes line up (a:pPr/@fontAlgn): base (and auto), t, ctr or b.</summary>
    public string FontAlign { get; init; } = "auto";

    /// <summary>A right-to-left paragraph (a:pPr/@rtl): its margins, indent and bullet start on the right.</summary>
    public bool RightToLeft { get; init; }

    /// <summary>The East Asian line breaking rules (a:pPr/@eaLnBrk, on by default).</summary>
    public bool Kinsoku { get; init; } = true;

    /// <summary>Latin words may break anywhere to fill a line (a:pPr/@latinLnBrk).</summary>
    public bool LatinBreak { get; init; }

    /// <summary>Commas and full stops may hang past the end of a line (a:pPr/@hangingPunct, with the kinsoku rules).</summary>
    public bool HangingPunctuation { get; init; }

    /// <summary>The paragraph's id in its document, which the places of its lines carry (see PlacesItem); null for none.</summary>
    public int? Id { get; init; }

    /// <summary>The offset of the paragraph's mark in its own text (see TextRun.Source): the text's length.</summary>
    public int Mark { get; init; }
}

/// <summary>A run placed on a line: X from the left edge of the text area, in points.</summary>
public sealed record PlacedRun(string Text, TextStyle Style, double X, double Width)
{
    /// <summary>The picture of a picture bullet and its height in points.</summary>
    public string? Picture { get; init; }

    /// <summary>An East Asian character that stays upright in vertical text.</summary>
    public bool Upright { get; init; }

    public double PictureHeight { get; init; }

    /// <summary>How far the run is raised above the line's baseline (points): fontAlgn t, ctr and b.</summary>
    public double Lift { get; init; }

    /// <summary>Text at an odd bidi level, shaped and drawn right to left.</summary>
    public bool RightToLeft { get; init; }

    /// <summary>Where the run's text starts in its paragraph's text; -1 for bullets.</summary>
    public int Start { get; init; } = -1;

    /// <summary>Whether its last character is an ellipsis the layout added (bodyPr vertOverflow ellipsis).</summary>
    public bool Ellipsis { get; init; }

    /// <summary>Of a bullet the letters whose line goes through it and on to them (see Bullet.Struck).</summary>
    public TextStyle? Struck { get; init; }
}

public sealed class LaidOutLine
{
    /// <summary>Index of the paragraph the line belongs to (animations address paragraphs).</summary>
    public int Paragraph { get; set; }

    /// <summary>The text of the paragraph the line belongs to (caps applied), which the runs' starts index.</summary>
    public string ParagraphText { get; set; } = "";

    /// <summary>Baseline from the top of the text area, in points.</summary>
    public double Baseline { get; set; }
    public double Ascent { get; init; }
    public double Descent { get; init; }

    /// <summary>The descent the line would have at single spacing, which its glyphs reach below its baseline (see LaidOutText.Bound).</summary>
    public double SingleDescent { get; init; }

    /// <summary>What it takes below its baseline where it ends a text, for the height the text is placed by (LaidOutText.Bound).</summary>
    public double Ending { get; init; }

    /// <summary>How high the line would be at single spacing.</summary>
    public double Single { get; init; }

    /// <summary>How far the marks behind its letters (a:highlight) reach above and below its baseline (see TextLayout.Marks).</summary>
    public (double Above, double Below) Marks { get; init; }
    public double Width { get; init; }

    /// <summary>
    /// From where to where the gradients of its letters run, from the left of the text area (points): from the edge its paragraph begins at, before the
    /// margin, the indent and the label, moved as the line is aligned, to its last letter; in a paragraph that runs from right to left from its last letter
    /// to that edge and beyond it by the blanks that end the line (measured with 40 paragraphs in five alignments with margins, indents, labels and tabs).
    /// </summary>
    public (double From, double To) Painted { get; set; }

    /// <summary>The paragraph's alignment (l, ctr, r, just …).</summary>
    public string Align { get; init; } = "l";

    /// <summary>Where the line's text would start without its alignment, from the left of the text area (points).</summary>
    public double Start { get; init; }

    /// <summary>
    /// How wide a text area has to be for the line in a shape of an OpenDocument file: with the spaces that end it, where its paragraph
    /// ends or breaks there, and what the paragraph keeps free on both sides; the indent of a first line takes nothing of it, but twice as
    /// much as it stands out to the left (measured with LibreOffice; see TextLayout.PlaceBlock); null in other files.
    /// </summary>
    public double? Extent { get; init; }

    /// <summary>Whether its spaces are wider than their font has them, for it to reach both sides.</summary>
    public bool Spread { get; init; }

    public List<PlacedRun> Runs { get; } = [];

    /// <summary>The paragraph's id that its places carry (see ParagraphInput.Id), null for none.</summary>
    public int? Id { get; set; }

    /// <summary>
    /// For every character of ParagraphText the offset in its paragraph's own text that it shows (see TextRun.Source), -1
    /// for one that shows none.
    /// </summary>
    public int[] Sources { get; set; } = [];

    /// <summary>Whether the line is its paragraph's last, which ends with the paragraph's mark (at Mark in its own text).</summary>
    public bool Last { get; set; }

    public int Mark { get; set; }

    /// <summary>The index in ParagraphText of the line break (a:br) that ends the line, -1 where none does.</summary>
    public int Break { get; set; } = -1;

    /// <summary>The letters a line without any would have, which make its height; null for lines that show some.</summary>
    public TextStyle? Blank { get; set; }

    /// <summary>
    /// The line's tabs, which draw nothing but a mark: each one's index in ParagraphText, where it reaches from and to, from the
    /// left of the text area (points), and its look, in reading order.
    /// </summary>
    public List<(int Index, double From, double To, TextStyle Style)> Tabs { get; } = [];

    /// <summary>
    /// Where the line's text begins in reading order with its alignment, from the left of the text area (points): where
    /// the cursor of an empty line stands.
    /// </summary>
    public double Origin { get; set; }

    /// <summary>Moves what the line places across by <paramref name="dx"/> points: its runs, its tabs and its origin.</summary>
    public void Shift(double dx)
    {
        var runs = Runs.Select(r => r with { X = r.X + dx }).ToList();
        Runs.Clear();
        Runs.AddRange(runs);
        for (var i = 0; i < Tabs.Count; i++)
            Tabs[i] = Tabs[i] with { From = Tabs[i].From + dx, To = Tabs[i].To + dx };
        Painted = (Painted.From + dx, Painted.To + dx);
        Origin += dx;
    }

    /// <summary>A copy of the line at another baseline, its runs moved across by <paramref name="dx"/> points (see Shift).</summary>
    public LaidOutLine Moved(double dx, double baseline)
    {
        var moved = new LaidOutLine
        {
            Paragraph = Paragraph, ParagraphText = ParagraphText, Baseline = baseline, Ascent = Ascent, Descent = Descent, SingleDescent = SingleDescent, Ending = Ending, Single = Single, Marks = Marks, Width = Width, Align = Align,
            Start = Start, Extent = Extent, Spread = Spread, Id = Id, Sources = Sources, Last = Last, Mark = Mark, Break = Break, Blank = Blank, Origin = Origin, Painted = Painted,
        };
        moved.Runs.AddRange(Runs);
        moved.Tabs.AddRange(Tabs);
        moved.Shift(dx);
        return moved;
    }
}

public sealed class LaidOutText
{
    public List<LaidOutLine> Lines { get; } = [];

    /// <summary>Height of the text block from the top of the first line to the bottom of the last, in points.</summary>
    public double Height { get; set; }

    /// <summary>
    /// Whether the lines are columns of stacked letters lying on their left side, for WordArt: each letter is a run as long as its cell,
    /// its line's baseline the column's middle.
    /// </summary>
    public bool Lying { get; init; }

    /// <summary>
    /// The text block's height as PowerPoint measures it to fit text to its shape (TextRange.BoundHeight): to the last
    /// line's baseline and the descent it has at single spacing (measured with PowerPoint 365's object model: Aptos,
    /// Calibri, Arial and Times New Roman at 12, 24 and 48 pt, at 80, 100 and 150 % line spacing, all to 0.001 pt),
    /// where Height takes the descent of its spacing. By it a text stands in the middle or at the bottom of its shape, and
    /// a table's row grows (measured from 80 to 200 % and with exact spacing: at the bottom the last line always stands alike).
    /// In the shapes of OpenDocument files it is Height (measured with LibreOffice at 80 and 90 %, at every anchor).
    /// </summary>
    public double Bound { get => bound ?? Height; set => bound = value; }

    /// <summary>
    /// How high the text is without the empty paragraphs that end it, but with the room below the one before them: by this LibreOffice shrinks
    /// a text to its shape (measured with 562 boxes).
    /// </summary>
    public double Filled { get; set; }

    double? bound;

    /// <summary>The last paragraph's space after, which Height leaves out unless the body asks for it (bodyPr spcFirstLastPara).</summary>
    public double After { get; set; }
}

/// <summary>
/// Lays out paragraphs like PowerPoint: own line breaking with shaped widths and PowerPoint's vertical line
/// model, measured with the text-metrics calibration deck (catalog: engine.textLayout):
/// <list type="bullet">
/// <item>Single line height S = 1.2 × font size; multiples scale it; exact spacing is rounded to whole points.</item>
/// <item>At single spacing the baseline sits at S × ascent ratio of the font. Above single spacing it sits at
/// H × min(0.75, ascent ratio); below, at max(S × ratio − (S − H), H × min(0.75, ratio)).</item>
/// <item>A line is as high as its largest font's line; its baseline divides that height as the largest ascent and
/// descent of its runs divide theirs (see <see cref="LineMetrics"/>); bullets do not count, an empty line is as high as
/// its break.</item>
/// <item>Space before is ignored for the first paragraph, space after for the last, unless the body asks for them
/// (bodyPr spcFirstLastPara); percentages refer to 1.2 × font size.</item>
/// <item>Widths add up glyph advances rounded to PowerPoint's master units (1/8 point), see
/// <see cref="FontData.LayoutAdvances"/>.</item>
/// </list>
/// </summary>
public static class TextLayout
{
    /// <param name="trailingSpaces">Whether the spaces that end a line take room in it, which they do in text that does
    /// not wrap (see BreakLines).</param>
    public static LaidOutText Layout(IReadOnlyList<ParagraphInput> paragraphs, double width, bool wrap, bool spaceFirstLast = false,
        bool trailingSpaces = false)
    {
        var result = new LaidOutText();
        double cursor = 0;
        double pendingAfter = 0;
        var filled = false;

        for (var p = 0; p < paragraphs.Count; p++)
        {
            var paragraph = paragraphs[p];
            var firstSize = paragraph.Runs.FirstOrDefault(r => r.Text != "\n")?.Style is { } firstStyle ? firstStyle.LineSize ?? firstStyle.Size : paragraph.EndStyle.Size;
            var (natural, open) = (paragraph.EndStyle.Natural, paragraph.EndStyle.OpenDocument);
            var lines = natural ? BreakLines(paragraph, width, wrap, trailingSpaces).ToList() : BreakLines(paragraph, width, wrap, trailingSpaces);
            if (filled)
                result.Filled = cursor + pendingAfter;
            filled = paragraph.Runs.Exists(r => r.Text.Length > 0);
            if (p > 0 || spaceFirstLast)
                cursor += pendingAfter + (natural ? paragraph.SpaceBefore.Of(((List<LaidOutLine>)lines)[0].Single) : open ? LineSpacing.Hundredths(paragraph.SpaceBefore.Points(firstSize)) : paragraph.SpaceBefore.Points(firstSize));
            pendingAfter = natural ? paragraph.SpaceAfter.Of(((List<LaidOutLine>)lines)[^1].Single) : open ? LineSpacing.Hundredths(paragraph.SpaceAfter.Points(firstSize)) : paragraph.SpaceAfter.Points(firstSize);

            foreach (var line in lines)
            {
                line.Paragraph = p;
                line.Id = paragraph.Id;
                line.Baseline = cursor + line.Ascent;
                cursor = line.Baseline + line.Descent;
                result.Lines.Add(line);
            }
        }
        result.Height = cursor + (spaceFirstLast ? pendingAfter : 0);
        result.After = spaceFirstLast ? 0 : pendingAfter;
        result.Bound = result.Lines.Count > 0 ? result.Height - result.Lines[^1].Descent + result.Lines[^1].Ending : result.Height;
        if (filled)
            result.Filled = result.Height;
        return result;
    }

    /// <summary>Ascent and descent of a run per PowerPoint's line model.</summary>
    public static (double Ascent, double Descent) Metrics(TextStyle style, LineSpacing spacing)
    {
        if (style.OpenDocument && Single(style) is var (up, down))
            return OpenMetrics(up, down, spacing);
        if (!style.Natural)
            return Metrics(1.2 * (style.LineSize ?? style.Size), style.LineRatio, spacing, false);
        var (above, below) = Single(style);
        return Metrics(above + below, above / (above + below), spacing, true);
    }

    /// <summary>A line of an OpenDocument file's shapes (see TextStyle.OpenDocument) that takes so much above and below its baseline at single spacing.</summary>
    static (double Ascent, double Descent) OpenMetrics(double above, double below, LineSpacing spacing)
    {
        var whole = above + below;
        if (spacing.Exact)
            return (above + spacing.Value - whole, below);
        var height = whole * Math.Max(0.01, spacing.Value);
        if (spacing.Value < 1 && !spacing.Truncated && LineSpacing.Hundredths(height * 0.8) is var ascent)
            return (ascent, LineSpacing.Hundredths(height) - ascent);
        return (above + (spacing.Truncated ? Math.Floor(Math.Round(whole * 2540 / 72, 6) * spacing.Value) * 72 / 2540 : LineSpacing.Hundredths(height)) - whole, below);
    }

    /// <summary>What a run takes above and below its baseline at single spacing.</summary>
    static (double Above, double Below) Single(TextStyle style)
    {
        var size = style.LineSize ?? style.Size;
        if (style.Even)
            return (size, 0.2 * size);
        if (style.OpenDocument)
            return Docx.Layout.WordFonts.OpenMetrics(style.Font.Data, size, style.Raster, false, 2540);
        if (style.Natural)
        {
            // The gap between lines, the letters above and below their line each in units of 1/14400 inch (measured in TextRange2.BoundHeight: six lines of Arial at 12 points are 82.83 high, of Times New Roman 82.8).
            var font = style.Font.Data;
            var (whole, down) = Docx.Layout.WordFonts.LineMetrics(font, size);
            var gap = Math.Max(0, font.Typo is { Use: true } typo ? typo.LineGap * size : whole - Docx.Layout.WordFonts.LineMetrics(font, size, Docx.Layout.LineHeights.NoLeading).Above);
            return (TextStyle.Units(gap) + TextStyle.Units(whole - gap), TextStyle.Units(down));
        }
        var (single, ratio) = (1.2 * size, style.LineRatio);
        return (single * ratio, single * (1 - ratio));
    }

    /// <summary>
    /// Ascent and descent of a line of text in <paramref name="styles"/> per PowerPoint's line model (catalog:
    /// text.spacing): in fonts of one ascent ratio the largest ascent and descent of its runs; in fonts of different
    /// ones as high as the line of its largest font, its baseline dividing that height as the largest ascent and descent
    /// of its fonts at single spacing divide theirs, the line break ending it or the paragraph's mark after it
    /// (<paramref name="terminator"/>, already at the size of the run before it) among them (measured with
    /// local/mixfonts-a to -d in PowerPoint's PDF: fonts whose ascents and descents differ, at one size and at two, three
    /// in a line, at 80, 100 and 150 % and exactly 36 pt, breaks and marks of fonts and sizes of their own, Chinese and
    /// Latin text, all within 0.1 pt; a break's or mark's own size counts for nothing).
    /// </summary>
    static (double Ascent, double Descent) LineMetrics(List<TextStyle> styles, TextStyle? terminator, LineSpacing spacing)
    {
        if (styles.Any(s => s.Inline != null))
            return ObjectMetrics(terminator is { } after ? [.. styles, after] : styles, spacing);
        if (styles[0].OpenDocument)
        {
            var all = styles.Select(Single).ToList();
            return OpenMetrics(all.Max(s => s.Above), all.Max(s => s.Below), spacing);
        }
        var fonts = terminator is { } end ? [.. styles, end] : styles;
        var ratio = fonts[0].LineRatio;
        if (fonts.All(s => s.LineRatio == ratio))
        {
            double ascent = 0, descent = 0;
            foreach (var style in styles)
            {
                var (a, d) = Metrics(style, spacing);
                ascent = Math.Max(ascent, a);
                descent = Math.Max(descent, d);
            }
            return (ascent, descent);
        }
        var (above, below) = (0.0, 0.0);
        foreach (var style in fonts)
        {
            var (a, b) = Single(style);
            (above, below) = (Math.Max(above, a), Math.Max(below, b));
        }
        // Where lines are as high as their fonts say, that is all of them together.
        var natural = styles[0].Natural;
        return Metrics(natural ? above + below : 1.2 * styles.Max(s => s.LineSize ?? s.Size), above / (above + below), spacing, natural);
    }

    /// <summary>
    /// How far the marks behind the letters of a line (a:highlight) reach above and below its baseline, the same for all of them: as far down as
    /// the line of any of its fonts would at single spacing, and from there as high up as Windows says those letters are (usWinAscent and
    /// usWinDescent), the font of the break that ends the line or of the paragraph's mark among them at the size of the letters before it. Spacing
    /// between lines and letters counts for nothing, nor does a bullet (measured in PowerPoint's pictures of 1280 and 3840 pixels: 12 to 50 points
    /// in Arial, Times New Roman, Calibri, Segoe UI, Courier New, Yu Gothic and others, 70 to 300 % and exact spacing, two fonts in a line). Null
    /// for lines that are as high as something else says, and for those without letters.
    /// </summary>
    static (double Above, double Below)? Marks(List<TextStyle> styles)
    {
        var letters = styles.Where(s => s.Inline == null).ToList();
        if (letters.Count == 0 || letters.Any(s => s.Natural || s.Even || s.OpenDocument))
            return null;
        var (above, below) = (0.0, 0.0);
        foreach (var style in letters)
        {
            var (font, down) = (style.Font.Data, Single(style).Below);
            (above, below) = (Math.Max(above, (font.WinAscent + font.WinDescent) * (style.LineSize ?? style.Size) - down), Math.Max(below, down));
        }
        return (above, below);
    }

    /// <summary>
    /// Ascent and descent of a line with equations in it: as high as the highest of them and of the text beside them, the break that ends the line or
    /// the paragraph's mark among that, its baseline dividing it as what they all take above and below theirs does. A line of an equation alone that
    /// is not the paragraph's last is thus only as high as that, 1.17 times its size and not 1.2 times (measured in PowerPoint's PDF: equations of 10
    /// to 66 pt, alone and among text, fractions, scripts and integrals, at 50 to 300 % and exactly 15 to 60 pt, all within 0.1 pt). The pieces of one
    /// equation count as one that reaches as high as the highest and as low as the lowest of them, two equations with text between them by themselves
    /// (measured likewise: a raised fraction and a lowered one in one equation and in two, beside text of 10 to 40 pt).
    /// </summary>
    static (double Ascent, double Descent) ObjectMetrics(List<TextStyle> styles, LineSpacing spacing)
    {
        var (single, above, below) = (0.0, 0.0, 0.0);
        foreach (var part in styles.GroupBy(style => style.Inline is { } inline ? inline.Whole ?? inline : (object)style))
        {
            var (a, b) = (0.0, 0.0);
            foreach (var style in part)
            {
                var (up, down) = style.Inline is { } inline ? (inline.Ascent, inline.Descent) : Single(style);
                (a, b) = (Math.Max(a, up), Math.Max(b, down));
            }
            (single, above, below) = (Math.Max(single, a + b), Math.Max(above, a), Math.Max(below, b));
        }
        return Metrics(single, above / (above + below), spacing, styles[0].Natural);
    }

    /// <summary>
    /// Ascent and descent of a line that is <paramref name="single"/> high at single spacing, where its baseline divides it at <paramref name="ratio"/>.
    /// At other spacings a quarter of it lies below the baseline, and as much more as its letters take more than a quarter at single spacing. A
    /// closer line takes no more there than the letters do, and in a wider one it is just that while a quarter of the line is less (measured in
    /// PowerPoint's PDF: 15 fonts of ratios 0.48 to 0.81 at 50 to 300 % and exactly 15 and 40 pt, all within 0.1 pt).
    /// </summary>
    static (double Ascent, double Descent) Metrics(double single, double ratio, LineSpacing spacing, bool natural)
    {
        var height = spacing.Exact ? Math.Round(spacing.Value, natural ? MidpointRounding.AwayFromZero : MidpointRounding.ToEven) : single * Math.Max(0.01, spacing.Value);
        var (quarter, below) = (height / 4, single * (1 - ratio));
        var descent = quarter + Math.Max(0, below - single / 4);
        if (height <= single + 1e-9 ? descent > below : quarter <= below)
            descent = below;
        return (height - descent, descent);
    }

    sealed class Segment(int start, int end)
    {
        public int Start { get; } = start;
        public int End { get; } = end;

        /// <summary>Whether it is a link or field of an OpenDocument file's shape (see TextRun.Field).</summary>
        public bool IsField { get; set; }
        public double Width { get; set; }
        public double TrailingWidth { get; set; }
        public bool IsBreak { get; set; }
        public bool IsTab { get; set; }
    }

    /// <param name="trailingSpaces">
    /// Whether the spaces ending a line count in its width and so in its alignment. Lines that wrap hang them past
    /// their end, the paragraph's last line too (measured: LibreOffice's oox/tdf139618_ThemeColorTransparency, "Happy "
    /// centered in 96 pt as "Happy"); text that does not wrap keeps them, before a line break too (measured: centered
    /// lines ending in a space half a space further left than without it, in POI's
    /// aascu.org_workarea_downloadasset.aspx_id=5864 "Why Such Urgency " at 44 pt 9 px, the title of slide 7 at 20 pt 4
    /// px, Open XML SDK's o09_Performance_typical "Shaded " and "Workgroup " before a break in Arial bold 18 and 20 pt
    /// 3.5 px, POI's alterman_security "FPKI Medium &amp; " 3.3 px).
    /// </param>
    static List<LaidOutLine> BreakLines(ParagraphInput paragraph, double width, bool wrap, bool trailingSpaces = false)
    {
        // Flatten the runs into one string with a style per character (caps applied, which keeps the length) and the
        // offset each character shows in its paragraph's own text.
        var chars = new System.Text.StringBuilder();
        var styles = new List<TextStyle>();
        var sources = new List<int>();
        var fields = paragraph.Runs.Exists(r => r.Field > 0) ? new List<int>() : null;
        foreach (var run in paragraph.Runs)
        {
            var text = run.Style.AllCaps ? run.Text.ToUpperInvariant() : run.Text;
            chars.Append(text);
            fields?.AddRange(Enumerable.Repeat(run.Swallowed ? -1 : run.Field, text.Length));
            styles.AddRange(Enumerable.Repeat(run.Style, text.Length));
            for (var i = 0; i < text.Length; i++)
                sources.Add(run.Source < 0 ? -1 : run.Atomic ? run.Source : run.Source + i);
        }
        var all = chars.ToString();
        var offsets = sources.ToArray();
        var breaks = LineBreaker.Opportunities(all, paragraph.Kinsoku);
        if (paragraph.EndStyle.OpenDocument)
            LineBreaker.OpenDocument(all, breaks);
        for (var i = 0; i < all.Length - 1; i++)
        {
            if (styles[i].Inline is { } inline && styles[i + 1].Inline != null)
                breaks[i] = inline.Ends;
        }
        for (var i = 0; i < (fields?.Count ?? 0) - 1; i++)
        {
            if (fields![i] > 0 || fields[i + 1] > 0)
                breaks[i] = fields[i] != fields[i + 1];
        }
        // Bidi levels of the paragraph (catalog: text.rtl); neutrals the rules leave open follow their run's language, but not in files of other
        // programs, where the letters alone decide and brackets go in pairs (measured with LibreOffice).
        var levels = paragraph.EndStyle.OpenDocument ? Bidi.Levels(all, paragraph.RightToLeft, brackets: true)
            : Bidi.Levels(all, paragraph.RightToLeft, i => i < styles.Count ? styles[i].RightToLeft : null);

        // Segments end at break opportunities, line breaks and tabs.
        var segments = new List<Segment>();
        var segmentStart = 0;
        for (var i = 0; i < all.Length; i++)
        {
            if (all[i] is '\n' or '\t')
            {
                if (i > segmentStart) segments.Add(new Segment(segmentStart, i));
                segments.Add(new Segment(i, i + 1) { IsBreak = all[i] == '\n', IsTab = all[i] == '\t' });
                segmentStart = i + 1;
            }
            else if (breaks[i] || i == all.Length - 1)
            {
                segments.Add(new Segment(segmentStart, i + 1));
                segmentStart = i + 1;
            }
        }
        foreach (var s in segments.Where(s => !s.IsBreak && !s.IsTab))
        {
            if (fields != null && fields[s.Start] > 0)
            {
                (s.IsField, s.Width) = (true, Measure(all, styles, s.Start, s.End));
                continue;
            }
            s.Width = Measure(all, styles, s.Start, s.End) + KerningAcross(all, styles, s.End);
            var trailing = s.End;
            while (trailing > s.Start && all[trailing - 1] == ' ') trailing--;
            s.TrailingWidth = s.Width - Measure(all, styles, s.Start, trailing) + (trailing == s.End && trailing > s.Start ? styles[trailing - 1].Inline?.Trailing ?? 0 : 0);
        }

        var lines = new List<LaidOutLine>();
        var bulletWidth = paragraph.Bullet is { } b
            ? b.Picture != null ? b.PictureHeight * b.PictureAspect : b.Style.Width(b.Text, b.Style.Kerning)
            : 0;
        var limit = width - paragraph.MarginRight;
        // PowerPoint breaks lines on its master units: kerning and letter spacing may end a line within one, which needs room for all of it (measured
        // with 1,100 boxes a hundredth of a point or a tenth of a unit apart, in two fonts with six letter spacings and with eight pairs of insets).
        var onUnits = !paragraph.EndStyle.OpenDocument && !paragraph.EndStyle.Unrounded;
        bool Past(double end) => onUnits ? Math.Ceiling(end * 8 - 0.01) / 8 > limit + 0.001 : end > limit + 0.01;
        // A hanging indent reaching left of the text area starts the first line at its edge (measured: marL 0 with indent -27 pt
        // puts the bullet at 0 and the text behind it at 27 pt); the lines after it begin at the margin all the same, right of it
        // or left (measured with margins of 0 to 40 pt and indents of -27 and -60, with and without a bullet, aligned to the left,
        // the middle and the right).
        var marginLeft = EffectiveMargin(paragraph);
        var laterStart = paragraph.EndStyle.OpenDocument ? marginLeft : paragraph.MarginLeft;
        var firstStart = marginLeft + paragraph.Indent;
        // A number in two fonts or sizes is as wide as its pieces together (Bullet.After).
        bulletWidth += paragraph.Bullet?.AfterWidths.Sum() ?? 0;
        var textStart = paragraph.Begins is { } begins ? Math.Max(begins.Words, paragraph.Bullet != null ? begins.Label + bulletWidth : 0)
            : paragraph.Bullet != null ? Math.Max(Math.Max(marginLeft, firstStart), BulletAt(paragraph) + bulletWidth) : firstStart;

        var current = new List<(int Start, int End, double X)>();
        // The tabs on the current line, where each reaches from and to before the line is aligned.
        var lineTabs = new List<(int Index, double From, double To)>();
        var x = textStart;
        var lineStart = textStart;
        var lastContentEnd = textStart;
        var first = true;
        var endsWithBreak = false;

        // What letters are set apart counts behind the last one of a line in an OpenDocument file's shape only where a line break follows
        // (measured with LibreOffice, spaces that end a paragraph alike).
        double Apart(int start, int end) => paragraph.EndStyle.OpenDocument && end > start && end <= styles.Count ? Math.Max(0, styles[end - 1].LetterSpacing) : 0;

        // Whether the line is one of a field that goes on in the next: it is no higher than its letters stand above their baseline then.
        var goesOn = false;

        void Finish(bool lastOfParagraph, int lineBreak = -1, bool beforeField = false)
        {
            var apart = lineBreak < 0 && current.Count > 0 ? Apart(current[^1].Start, current[^1].End) : 0;
            var blank = apart > 0 && x - lastContentEnd > 0.001;
            var line = BuildLine(paragraph, all, styles, levels, current, lineStart, lastContentEnd - (blank ? 0 : apart), width, first, lastOfParagraph, bulletWidth, lineTabs,
                paragraph.EndStyle.OpenDocument ? Math.Max(0, x - lastContentEnd - (blank && lastOfParagraph ? apart : 0)) : 0, lastOfParagraph || lineBreak >= 0 || beforeField, paragraph.EndStyle.OpenDocument && lineBreak >= 0, goesOn);
            line.ParagraphText = all;
            line.Sources = offsets;
            line.Last = lastOfParagraph;
            line.Mark = paragraph.Mark;
            line.Break = lineBreak;
            lines.Add(line);
            current = [];
            lineTabs = [];
            first = false;
            x = lineStart = lastContentEnd = laterStart;
        }

        // A tab from the position it stands at to its stop. In an OpenDocument file's shape it reaches no further than the line, and one that ends
        // a line counts for where that stands.
        void Tab(Segment tab)
        {
            var from = x;
            // LibreOffice lets no stop lie further from the shape's edge than the line is long, whatever its indent (measured: 1120 paragraphs).
            x = TabStop(paragraph, all, styles, tab.End, x, wrap ? limit - lineStart : double.PositiveInfinity);
            lineTabs.Add((tab.Start, from, x));
            if (paragraph.EndStyle.OpenDocument)
                lastContentEnd = x;
        }

        // A word longer than the room left, broken between characters. Its trailing spaces hang at the end of its last
        // piece, as they do after any word (measured: "き 2024" in mongolianVert columns one character long takes no
        // column for the space). A line holds at least one character, unless a tab stands before them (tab: its index).
        void BreakBetweenCharacters(Segment segment, int? tab)
        {
            var start = segment.Start;
            var wordEnd = segment.End;
            while (wordEnd > start && all[wordEnd - 1] == ' ') wordEnd--;
            while (start < segment.End)
            {
                var end = start;
                while (end < wordEnd && !Past(x + Measure(all, styles, start, end + 1))) end++;
                if (end == start && tab == null) end = start + 1;
                if (end >= wordEnd) end = segment.End;
                if (end > start)
                {
                    current.Add((start, end, x));
                    lastContentEnd = x + Measure(all, styles, start, Math.Min(end, wordEnd));
                    x += Measure(all, styles, start, end);
                }
                else
                    current.Add((tab!.Value, tab.Value, x));   // a line of only the tab keeps the tab's style
                tab = null;
                if (end < segment.End) Finish(false);
                start = end;
            }
        }

        // The tabs since the line's last word: a tab binds to the word after it.
        var tabs = new List<Segment>();

        // In an OpenDocument file's shape tabs stay on their line, and what has no room behind them begins the next one (measured with LibreOffice:
        // 549 paragraphs with stops of all kinds before, at and beyond the end of the line).
        void EndBehindTabs()
        {
            if (current.Count == 0)
                current.Add((tabs[0].Start, tabs[0].Start, x));
            Finish(false);
            tabs.Clear();
        }

        // A field longer than a line breaks at any letter; its lines stand as far below each other as their letters reach above the baseline, begin
        // all where the whole of it would begin if it stood in one line, and what follows begins a new line (measured with LibreOffice: 476
        // paragraphs with fields of one to three lines and text around them).
        void Divide(Segment field)
        {
            var (from, at) = (x, field.Start);
            while (at < field.End)
            {
                var end = at + 1;
                while (end < field.End && from + Measure(all, styles, at, end + 1) <= limit + 0.01)
                    end++;
                current.Add((at, end, from));
                (lineStart, lastContentEnd, x) = (from, from + field.Width, from + field.Width);
                goesOn = end < field.End;
                if (goesOn)
                    Finish(false);
                at = end;
            }
        }

        // Whether the last line is that of a field of several lines.
        var divided = false;
        foreach (var segment in segments)
        {
            endsWithBreak = false;
            if (divided)
            {
                divided = false;
                Finish(false);
                if (segment.IsBreak && fields![segment.Start] < 0)
                    continue;
            }
            if (segment.IsField)
            {
                if (wrap && Past(x + segment.Width))
                {
                    if (tabs.Count > 0)
                        EndBehindTabs();
                    else if (current.Count > 0)
                        Finish(false, beforeField: true);
                }
                tabs.Clear();
                if (wrap && Past(x + segment.Width) && segment.End - segment.Start > 1)
                {
                    Divide(segment);
                    divided = true;
                    continue;
                }
                current.Add((segment.Start, segment.End, x));
                x = lastContentEnd = x + segment.Width;
                continue;
            }
            if (segment.IsBreak)
            {
                current.Add((segment.Start, segment.Start, x));   // keeps the break's style for empty lines
                Finish(false, segment.Start);
                endsWithBreak = true;
                tabs.Clear();
                continue;
            }
            if (segment.IsTab)
            {
                if (wrap && paragraph.EndStyle.OpenDocument && x >= limit - 0.01)
                {
                    if (tabs.Count > 0)
                        EndBehindTabs();
                    else if (current.Count > 0)
                        Finish(false);
                }
                tabs.Add(segment);
                Tab(segment);
                continue;
            }

            var content = segment.Width - segment.TrailingWidth;
            // A line of an OpenDocument file's shape ends behind a slash only where the letter after it had room too (measured with LibreOffice).
            var ahead = paragraph.EndStyle.OpenDocument && all[segment.End - 1] == '/' && segment.End < all.Length ? Measure(all, styles, segment.End, segment.End + 1) : 0;
            // How much of the line it needs where it ends that.
            var needed = content;
            if (paragraph.EndStyle.OpenDocument)
            {
                var visible = segment.End;
                while (visible > segment.Start && all[visible - 1] == ' ')
                    visible--;
                needed -= Apart(segment.Start, visible);
            }
            // PowerPoint's equations are a little wider, each of their letters rounded to its device (measured: pieces with 0.27 pt to spare by
            // the widths here begin a new line, those with 0.65 pt do not).
            if (styles[segment.Start].Inline != null || current.Any(piece => piece.End > piece.Start && styles[piece.Start].Inline != null))
                needed += 0.4;
            // Hanging punctuation stays on the line even past its end (measured: 、 and 。 hang, the character before
            // them is not pushed to the next line).
            var hanging = paragraph.HangingPunctuation && paragraph.Kinsoku ? HangingWidth(all, styles, segment) : 0;
            // A word that does not fit after a tab takes the tab to the next line, and a tab that starts a line keeps
            // what fits of the word after its stop, possibly nothing (measured with stops near the end of a 385 pt
            // line: "Text⇥after" puts the tab on a line of its own and "after" on the next, a stop 35 pt earlier
            // keeps "afte" after it; a stop past the line's end leaves the tab alone).
            if (wrap && tabs.Count > 0 && paragraph.EndStyle.OpenDocument && Past(x + needed + ahead - hanging))
                EndBehindTabs();
            if (wrap && tabs.Count > 0 && Past(x + needed - hanging))
            {
                if (current.Count > 0)
                {
                    lineTabs.RemoveRange(lineTabs.Count - tabs.Count, tabs.Count);
                    Finish(false);
                    foreach (var tab in tabs)
                        Tab(tab);
                }
                if (Past(x + needed - hanging))
                {
                    BreakBetweenCharacters(segment, tabs[^1].Start);
                    tabs.Clear();
                    continue;
                }
            }
            tabs.Clear();
            // latinLnBrk: a Latin word that does not fit is broken to fill the line (measured).
            var breakWord = paragraph.LatinBreak && current.Count > 0 && Past(x + needed) && IsLatinWord(all, segment);
            if (wrap && current.Count > 0 && Past(x + needed + ahead - hanging) && !breakWord)
                Finish(false);

            if (wrap && Past(x + needed - hanging) && (current.Count == 0 || breakWord) && segment.End - segment.Start > 1)
            {
                BreakBetweenCharacters(segment, null);
                continue;
            }

            current.Add((segment.Start, segment.End, x));
            lastContentEnd = x + (trailingSpaces ? segment.Width : content);
            x += segment.Width;
        }
        // A last line of nothing but tabs keeps the first tab's style, as a line of only a tab does where a word moves on
        // (measured: poi/ae.ac.uaeu.faculty_nafaachbili_GeomLec1, slide 4: a paragraph of one tab in 28 pt between lines
        // of 28 pt takes their pitch, not that of its mark's 18 pt).
        if (current.Count == 0 && tabs.Count > 0)
            current.Add((tabs[0].Start, tabs[0].Start, x));
        if (current.Count > 0 || lines.Count == 0 || endsWithBreak)
            Finish(true);
        return lines;
    }

    /// <param name="tabs">The line's tabs, where each reaches from and to before the line is aligned (see LaidOutLine.Tabs).</param>
    /// <param name="trailing">
    /// How wide the spaces at its end are in a shape of an OpenDocument file: where they end a paragraph or stand before a break they count
    /// in right aligned lines and for the width of the block, but not in the middle (measured with LibreOffice).
    /// </param>
    /// <param name="ended">Whether the paragraph ends or breaks behind it, or a field without room there begins the next line.</param>
    /// <param name="broken">
    /// Whether a line break ends it in a shape of an OpenDocument file: the spaces before the break belong to what is centered then, as those at a
    /// paragraph's end do not, and take their share of what a justified line is spread by (measured with LibreOffice).
    /// </param>
    /// <param name="goesOn">Whether a field goes on in the next line, which stands as far below as this one's letters reach above its baseline.</param>
    static LaidOutLine BuildLine(ParagraphInput paragraph, string all, List<TextStyle> styles, byte[] levels,
        List<(int Start, int End, double X)> pieces, double lineStart, double contentEnd, double width,
        bool first, bool last, double bulletWidth, List<(int Index, double From, double To)> tabs, double trailing, bool ended, bool broken, bool goesOn)
    {
        // Vertical metrics (see LineMetrics). The line break ending it sizes the line only when it is otherwise empty
        // (measured: a 60 pt break after 20 pt text leaves the line 24 pt high, a 60 pt break alone makes it 72 pt),
        // unless it is a character of a run's text, which counts as the line's others do (measured: LibreOffice's
        // n828390_2, "Linux" at 20 pt ended by a 24 pt run of a newline); an empty last line takes the paragraph mark's.
        var characters = pieces.Where(p => p.End > p.Start).SelectMany(p => Enumerable.Range(p.Start, p.End - p.Start))
            .Where(i => i < styles.Count).ToList();
        // On the slides and in the drawings of OpenDocument the letters of a tab count as others do (measured with LibreOffice).
        if (paragraph.EndStyle.OpenDocument && tabs.Count > 0)
            characters = [.. characters.Concat(tabs.Select(t => t.Index)).Where(i => i < styles.Count).Distinct().Order()];
        var lineStyles = characters.Select(i => styles[i]).Distinct().ToList();
        double ascent, descent, singleAscent, singleDescent;
        TextStyle? blank = null;
        (double Above, double Below)? letters = null;
        if (lineStyles.Count == 0)
        {
            // The empty line behind a last break has the letters of the break there, not those of the paragraph's end.
            lineStyles = pieces.Count > 0 && pieces[0].Start < styles.Count ? [styles[pieces[0].Start]]
                : paragraph.EndStyle.OpenDocument && last && !first && styles.Count > 0 && styles.Count == all.Length && all[^1] == '\n' ? [styles[^1]] : [paragraph.EndStyle];
            blank = lineStyles[0];
            (ascent, descent) = Metrics(blank, last && paragraph.Bare is { } bare ? bare : paragraph.Spacing);
            (singleAscent, singleDescent) = Metrics(blank, LineSpacing.Single);
            if (all.Length == 0 && paragraph.Sign is { } sign && Single(sign) is var (up, down))
                ascent = Math.Max(ascent, up + down - descent);
        }
        else
        {
            var terminator = pieces[^1] is var (breakAt, breakEnd, _) && breakEnd == breakAt && breakAt < all.Length && all[breakAt] == '\n'
                ? styles[breakAt]
                : last ? paragraph.MarkStyle : null;
            if (terminator is { BreakInText: true } character)
                (lineStyles, terminator) = ([.. lineStyles, character], null);
            var ending = terminator is { } end ? end with { Size = styles[characters[^1]].Size } : null;
            (ascent, descent) = LineMetrics(lineStyles, ending, paragraph.Spacing);
            (singleAscent, singleDescent) = LineMetrics(lineStyles, ending, LineSpacing.Single);
            letters = Marks(ending is { } after ? [.. lineStyles, after] : lineStyles);
        }
        if (goesOn)
            (descent, singleDescent) = (0, 0);
        var marks = paragraph.EndStyle.OpenDocument ? (ascent, descent) : letters ?? (singleAscent, singleDescent);
        if (paragraph.RightToLeft || pieces.Any(p => Enumerable.Range(p.Start, p.End - p.Start).Any(i => i < levels.Length && levels[i] > 0)))
        {
            var turned = BuildBidiLine(paragraph, all, styles, levels, pieces, lineStart, width, first, last, ended, bulletWidth, ascent, descent, singleAscent, singleDescent, marks);
            turned.Blank = blank;
            return turned;
        }

        var lineWidth = contentEnd - lineStart;
        var available = width - paragraph.MarginRight - lineStart;
        var align = lineStyles.Count == 1 && lineStyles[0].Inline?.Align is { } own ? own : paragraph.Align;
        var offset = align switch
        {
            "ctr" => (available - lineWidth - (broken ? trailing : 0)) / 2,
            "r" => available - lineWidth - (ended ? trailing : 0),
            _ => 0,
        };
        // A line of a display equation that is wider than the room begins at its edge.
        if (!ReferenceEquals(align, paragraph.Align))
            offset = Math.Max(0, offset);

        // Justified lines (not the last one of a paragraph) spread the free space over the spaces.
        var spaceExtra = 0.0;
        var justify = (align is "just" or "justLow" && !last) || align is "dist" or "thaiDist";
        var filled = lineWidth + (broken ? trailing : 0);
        // The blanks of a line that is spread are not kerned with the letters beside them (measured with 16 paragraphs in four fonts at 11 to
        // 18 pt; the last lines of the paragraphs are kerned).
        var unkerned = justify && !paragraph.EndStyle.OpenDocument ? pieces.Select((p, k) => Enumerable.Range(p.Start + 1, Math.Max(0, p.End - p.Start - (k + 1 < pieces.Count && pieces[k + 1].Start == p.End ? 0 : 1)))
            .Where(i => i < all.Length && (all[i] == ' ' || all[i - 1] == ' ')).Sum(i => KerningAcross(all, styles, i))).ToArray() : null;
        if (unkerned != null && available > filled - unkerned.Sum())
            filled -= unkerned.Sum();
        else
            unkerned = null;
        if (justify && available > filled && CountInnerSpaces(all, pieces, broken) is var spaces and > 0)
            spaceExtra = (available - filled) / spaces;
        else
            unkerned = null;

        var line = new LaidOutLine
        {
            Ascent = ascent, Descent = descent, SingleDescent = singleDescent, Ending = paragraph.EndStyle.OpenDocument ? descent : singleDescent, Single = singleAscent + singleDescent, Marks = marks, Width = lineWidth, Align = align, Start = lineStart, Origin = lineStart + offset,
            Blank = blank,
            Extent = !paragraph.EndStyle.OpenDocument ? null
                : Math.Min(justify ? width : double.MaxValue, (first && paragraph.Bullet == null ? Math.Max(0, paragraph.MarginLeft - paragraph.Indent) : paragraph.MarginLeft)
                    + lineWidth + (justify || ended ? trailing : 0) + paragraph.MarginRight),
            Spread = spaceExtra > 0,
            Painted = (offset, lineStart + offset + lineWidth + spaceExtra * (spaceExtra > 0 ? CountInnerSpaces(all, pieces, broken) : 0)),
        };
        if (first && paragraph.Bullet is { Unseen: false } bullet)
            line.Runs.AddRange(BulletRuns(bullet, BulletAt(paragraph) + BulletShift(paragraph, bullet, bulletWidth) + offset, bulletWidth, false, BulletLift(bullet, paragraph.Spacing, singleAscent, singleDescent)));

        var shift = 0.0;
        for (var p = 0; p < pieces.Count; p++)
        {
            var (start, end, x) = pieces[p];
            if (end <= start)
                continue;
            // One placed run per style change inside the piece, each as wide as it is to where the next one stands.
            var goes = p + 1 < pieces.Count && pieces[p + 1] is var next && next.Start == end && next.End > end;
            var runStart = start;
            var runX = x + offset + shift;
            for (var i = start + 1; i <= end; i++)
            {
                if (i < end && ReferenceEquals(styles[i], styles[runStart]))
                    continue;
                var text = all[runStart..i];
                var w = Measure(all, styles, runStart, i) + (i < end || goes ? KerningAcross(all, styles, i) : 0);
                line.Runs.Add(new PlacedRun(text, styles[runStart], runX, w) { Lift = Lift(styles[runStart], paragraph, ascent, descent), Start = runStart });
                runX += w;
                runStart = i;
            }
            shift += spaceExtra * all[start..end].Count(c => c == ' ') - (unkerned?[p] ?? 0);
        }
        // A tab moves with the line's alignment and with the room justification gave the spaces before it.
        foreach (var (index, from, to) in tabs)
        {
            var widened = spaceExtra * pieces.Where(p => p.End <= index).Sum(p => all[p.Start..p.End].Count(c => c == ' '));
            line.Tabs.Add((index, from + offset + widened, to + offset + widened, styles[index]));
        }
        return line;
    }

    /// <summary>
    /// A line with right-to-left text (catalog: text.rtl): the pieces split where the style or the bidi level
    /// changes, put in visual order (L2) and placed from the left. A right-to-left paragraph starts on the right: its
    /// left margin, indent and bullet are measured from the right edge, alignment r is its start and l its end
    /// (measured); tabs count as their width only.
    /// The blanks behind the last word are letters of it where it runs against its paragraph, so that they keep it off the edge or the label
    /// it stands at, but where the line merely breaks there and has no label (measured with 100 paragraphs of Latin and Hebrew words, numbers and
    /// points in both directions, aligned to the left, the right and both sides).
    /// </summary>
    /// <param name="ended">Whether the paragraph ends or breaks behind it.</param>
    static LaidOutLine BuildBidiLine(ParagraphInput paragraph, string all, List<TextStyle> styles, byte[] levels,
        List<(int Start, int End, double X)> pieces, double lineStart, double width, bool first, bool last, bool ended, double bulletWidth,
        double ascent, double descent, double singleAscent, double singleDescent, (double Above, double Below) marks)
    {
        var justify = (paragraph.Align is "just" or "justLow" && !last) || paragraph.Align is "dist" or "thaiDist";
        // Logical items without the line's trailing spaces.
        var lastVisible = -1;
        foreach (var (start, end, _) in pieces)
        {
            for (var i = start; i < end; i++)
            {
                if (all[i] is not (' ' or '\n'))
                    lastVisible = Math.Max(lastVisible, i);
            }
        }
        var items = new List<(int Start, int End)>();
        foreach (var (start, end, _) in pieces)
        {
            var stop = Math.Min(end, lastVisible + 1);
            var runStart = start;
            for (var i = start + 1; i <= stop; i++)
            {
                var split = i == stop || !ReferenceEquals(styles[i], styles[runStart]) || levels[i] != levels[runStart]
                            || justify && (all[i] == ' ' || all[i - 1] == ' ');
                if (!split)
                    continue;
                if (i > runStart)
                    items.Add((runStart, i));
                runStart = i;
            }
        }
        var widths = items.Select((item, k) => Measure(all, styles, item.Start, item.End)
            + (k + 1 < items.Count && items[k + 1].Start == item.End && levels[item.Start] % 2 == 0 && levels[item.End] == levels[item.Start]
                && !(justify && (all[item.Start] == ' ' || all[item.End] == ' ')) ? KerningAcross(all, styles, item.End) : 0)).ToList();
        var order = items.Select(item => levels[item.Start]).ToList();
        var blanks = pieces.Sum(p => Math.Max(p.Start, lastVisible + 1) is var from && from < p.End ? Measure(all, styles, from, all[p.End - 1] == '\n' ? p.End - 1 : p.End) : 0);
        var kept = !paragraph.EndStyle.OpenDocument && lastVisible >= 0 && levels[lastVisible] % 2 == (paragraph.RightToLeft ? 0 : 1)
            && (ended || first && paragraph.Bullet is { Unseen: false }) ? blanks : 0;
        if (kept > 0)
            order.Add(levels[lastVisible]);
        var lineWidth = widths.Sum() + kept;
        var available = width - paragraph.MarginRight - lineStart;
        var spaces = justify ? items.Count(item => all[item.Start] == ' ') : 0;
        var spaceExtra = spaces > 0 && available > lineWidth ? (available - lineWidth) / spaces : 0;
        var used = lineWidth + spaceExtra * spaces;
        double x;
        if (paragraph.RightToLeft)
        {
            var (left, right) = (paragraph.MarginRight, width - lineStart);
            x = paragraph.Align switch
            {
                "l" => left,
                "ctr" => left + (right - left - used) / 2,
                _ when spaceExtra > 0 => left,
                _ => right - used,
            };
        }
        else
        {
            x = lineStart + paragraph.Align switch { "ctr" => (available - used) / 2, "r" => available - used, _ => 0 };
        }

        var line = new LaidOutLine
        {
            Ascent = ascent, Descent = descent, SingleDescent = singleDescent, Ending = paragraph.EndStyle.OpenDocument ? descent : singleDescent, Single = singleAscent + singleDescent, Marks = marks, Width = used, Align = paragraph.Align, Start = lineStart, Origin = paragraph.RightToLeft ? x + used : x,
        };
        line.Painted = paragraph.RightToLeft ? (x, x + used + lineStart + blanks - kept) : (x - lineStart, x + used);
        if (first && paragraph.Bullet is { Unseen: false } bullet)
        {
            var bulletAt = BulletAt(paragraph) + BulletShift(paragraph, bullet, bulletWidth);
            var bulletX = paragraph.RightToLeft ? width - bulletAt - bulletWidth : bulletAt + (x - lineStart);
            // The bullet stays beside the words also from right to left (measured with PowerPoint and LibreOffice).
            if (paragraph.RightToLeft)
                bulletX -= width - lineStart - x - used;
            line.Runs.AddRange(BulletRuns(bullet, bulletX, bulletWidth, paragraph.RightToLeft, BulletLift(bullet, paragraph.Spacing, singleAscent, singleDescent)));
        }
        foreach (var k in Bidi.Reorder(order))
        {
            if (k == items.Count)
            {
                x += kept;
                continue;
            }
            var (start, end) = items[k];
            line.Runs.Add(new PlacedRun(all[start..end], styles[start], x, widths[k])
            {
                Lift = Lift(styles[start], paragraph, ascent, descent),
                RightToLeft = levels[start] % 2 == 1,
                Start = start,
            });
            x += widths[k] + (justify && all[start] == ' ' ? spaceExtra : 0);
        }
        return line;
    }

    /// <summary>
    /// The runs of a bullet <paramref name="width"/> wide from x (points): its text, then the pieces after it in fonts of
    /// their own (Bullet.After). A bullet of a right-to-left paragraph reads right to left too ("1." shows as ".1",
    /// measured): its pieces in reverse order, each in visual order.
    /// </summary>
    static IEnumerable<PlacedRun> BulletRuns(Bullet bullet, double x, double width, bool rightToLeft, double lift = 0)
    {
        if (bullet.After.Count == 0)
        {
            yield return new PlacedRun(rightToLeft ? Visual(bullet.Text) : bullet.Text, bullet.Style, x, width)
            {
                Picture = bullet.Picture,
                PictureHeight = bullet.Picture != null ? bullet.PictureHeight : 0,
                Lift = lift,
                Struck = bullet.Struck,
            };
            yield break;
        }
        var after = bullet.After.Zip(bullet.AfterWidths, (p, w) => (p.Text, p.Style, Width: w)).ToList();
        List<(string Text, TextStyle Style, double Width)> pieces = [(bullet.Text, bullet.Style, width - after.Sum(p => p.Width)), .. after];
        if (rightToLeft)
            pieces.Reverse();
        foreach (var (text, style, w) in pieces)
        {
            yield return new PlacedRun(rightToLeft ? Visual(text) : text, style, x, w) { Lift = lift, Struck = text == bullet.Text ? bullet.Struck : null };
            x += w;
        }
    }

    /// <summary>
    /// How far a sign in the middle of its line stands above the baseline: the middle of its font's height on that of the line's at
    /// single spacing; closer lines move their baseline alone (measured with LibreOffice: signs of 25 to 200 % of the letters' size,
    /// spacings of 80 and 150 % and of 12 and 30 points).
    /// </summary>
    static double BulletLift(Bullet bullet, LineSpacing spacing, double above, double below)
    {
        if (!bullet.Centered)
            return bullet is { Picture: null, Style.Central: true } ? -bullet.Style.Middle : 0;
        var (up, down) = Single(bullet.Style with { Even = false });
        var middle = spacing is { Exact: false, Truncated: false, Value: < 1 and var share } ? (above + below) * (0.5 - 0.2 * share) : (above - below) / 2;
        return middle - (up - down) / 2;
    }

    /// <summary>A short right-to-left text (a bullet) in visual order, its brackets mirrored.</summary>
    static string Visual(string text)
    {
        var levels = Bidi.Levels(text, true);
        var order = Bidi.Reorder(levels);
        return string.Concat(order.Select(i => levels[i] % 2 == 1 ? Bidi.Mirror(text[i]) : text[i]));
    }

    /// <summary>
    /// How far fontAlgn raises a run above the baseline: t lines up the tops of the runs with the line's, b their
    /// bottoms, ctr their middles (measured); base and auto keep the baselines. Lines that run through the middle of the letters
    /// (TextStyle.Central) have the baselines below.
    /// </summary>
    static double Lift(TextStyle style, ParagraphInput paragraph, double lineAscent, double lineDescent)
    {
        var middle = style.Central && style.Inline == null ? style.Middle : 0;
        if (paragraph.FontAlign is not ("t" or "ctr" or "b"))
            return -middle;
        var (ascent, descent) = Metrics(style, paragraph.Spacing);
        return paragraph.FontAlign switch
        {
            "t" => lineAscent - ascent,
            "b" => descent - lineDescent,
            _ => (lineAscent - lineDescent - ascent + descent) / 2,
        } - middle;
    }

    /// <summary>
    /// The line cut to fit <paramref name="limit"/> points with an ellipsis: whole words come off its end until the
    /// text and the ellipsis fit (bodyPr vertOverflow ellipsis on the last line that fits).
    /// </summary>
    public static void Ellipsize(LaidOutLine line, double limit)
    {
        var runs = line.Runs.Where(r => r.Picture == null).ToList();
        if (runs.Count == 0)
            return;
        var last = runs[^1];
        var text = string.Concat(runs.Select(r => r.Text)).TrimEnd();
        double Width(string value) => last.Style.Width(value, last.Style.Kerning);
        var start = runs[0].X;
        var cut = text;
        while (cut.Length > 0 && start + Width(cut + "\u2026") > limit + 0.01)
        {
            var space = cut.TrimEnd().LastIndexOf(' ');
            cut = space > 0 ? cut[..space].TrimEnd() : cut[..^1];
        }
        foreach (var run in runs)
            line.Runs.Remove(run);
        // The shorter line keeps its paragraph's alignment.
        var shorter = line.Width - Width(cut + "\u2026");
        start += line.Align switch { "ctr" => shorter / 2, "r" => shorter, _ => 0 };
        line.Runs.Add(new PlacedRun(cut + "\u2026", last.Style, start, Width(cut + "\u2026")) { Start = runs[0].Start, Ellipsis = true });
        line.Tabs.Clear();
        line.Break = -1;
        line.Origin = start;
    }

    /// <summary>
    /// anchorCtr: the smallest box around the text is centered in the text area <paramref name="width"/> points wide,
    /// the paragraphs keep their alignment within it (measured on text boxes and table cells); a box wider than the
    /// area reaches out on both sides (measured: LibreOffice's oox/tdf151008_eaVertAnchor, columns of vertical text
    /// longer than their box, centered on it).
    /// </summary>
    public static void CenterBlock(LaidOutText layout, double width)
    {
        if (layout.Lines.Count == 0)
            return;
        var free = (width - layout.Lines.Max(l => l.Start + l.Width)) / 2;
        if (Math.Abs(free) <= 0.005)
            return;
        foreach (var line in layout.Lines)
        {
            var shift = line.Align switch { "ctr" => 0, "r" => -free, _ => free };
            if (shift == 0)
                continue;
            line.Shift(shift);
        }
    }

    /// <summary>How wide the widest line is without the spaces at its end; 0 where that is not known of every line.</summary>
    public static double Widest(LaidOutText layout) => layout.Lines.Count == 0 || layout.Lines.Exists(l => l.Extent == null) ? 0 : layout.Lines.Max(l => l.Extent ?? 0);

    /// <summary>
    /// The smallest box around the text of an OpenDocument file's shape placed across the text area, the paragraphs keeping their alignment
    /// within it (draw:textarea-horizontal-align, measured with LibreOffice: custom shapes, rectangles and frames with and without lines that
    /// break, in drawings, on slides and in texts).
    /// </summary>
    /// <param name="width">How wide the text area is.</param>
    /// <param name="share">How much of the free width stands left of it: 0 at the left, 1 at the right.</param>
    /// <param name="lay">The text laid out in another width, for lines that are spread to both sides.</param>
    public static LaidOutText PlaceBlock(LaidOutText layout, double width, double share, Func<double, LaidOutText> lay)
    {
        if (layout.Lines.Count == 0 || layout.Lines.Exists(l => l.Extent == null))
            return layout;
        var (block, laid) = (layout.Lines.Max(l => l.Extent ?? 0), width);
        if (block < width - 0.01 && layout.Lines.Exists(l => l.Spread))
            (layout, laid) = (lay(block + 0.005), block);
        foreach (var line in layout.Lines)
        {
            var shift = share * (width - block) + (block - laid) * line.Align switch { "ctr" => 0.5, "r" => 1, _ => 0 };
            if (Math.Abs(shift) > 0.005)
                line.Shift(shift);
        }
        return layout;
    }

    /// <summary>The width of the hanging punctuation at the end of a segment (before its trailing spaces).</summary>
    static double HangingWidth(string all, List<TextStyle> styles, Segment segment)
    {
        var end = segment.End;
        while (end > segment.Start && all[end - 1] == ' ') end--;
        var start = end;
        while (start > segment.Start && LineBreaker.Hanging.Contains(all[start - 1])) start--;
        return start < end ? Measure(all, styles, start, end) : 0;
    }

    /// <summary>Whether a segment is a Latin word (letters and digits of non-East Asian scripts).</summary>
    static bool IsLatinWord(string all, Segment segment)
    {
        var any = false;
        for (var i = segment.Start; i < segment.End; i++)
        {
            var c = all[i];
            if (c == ' ')
                continue;
            if (!char.IsLetterOrDigit(c) || LineBreaker.IsIdeographic(c) || c > '\u024F')
                return false;
            any = true;
        }
        return any;
    }

    /// <summary>The left margin the first line hangs from, moved right so that it does not start left of the text area.</summary>
    static double EffectiveMargin(ParagraphInput paragraph) => Math.Max(paragraph.MarginLeft, -paragraph.Indent);

    /// <summary>
    /// Where a bullet stands: at the first line's start for a hanging indent, at the margin for a first line
    /// indented further, whose text then starts at the indent (measured with the object model: marL 0 and indent
    /// 27 pt start the text at 27 pt, marL 36 and indent 0 right after the bullet; LibreOffice's bullet-indent).
    /// </summary>
    static double BulletAt(ParagraphInput paragraph) => paragraph.Begins?.Label ?? EffectiveMargin(paragraph) + Math.Min(0, paragraph.Indent);

    /// <summary>How far behind that place a sign stands that is centered in its room or ends with it (Bullet.Share).</summary>
    static double BulletShift(ParagraphInput paragraph, Bullet bullet, double width) =>
        bullet.Share * Math.Max(0, (paragraph.Begins is { } begins ? begins.Words - begins.Label : -paragraph.Indent) - width);

    /// <param name="trailing">Whether those at its end count too, which stand behind the last piece.</param>
    static int CountInnerSpaces(string all, List<(int Start, int End, double X)> pieces, bool trailing = false)
    {
        if (pieces.Count == 0) return 0;
        var text = string.Concat(pieces.Select(p => all[p.Start..p.End])).TrimEnd(' ');
        var behind = 0;
        if (trailing)
        {
            var visible = pieces.FindLast(p => all.AsSpan(p.Start, p.End - p.Start).ContainsAnyExcept(' '));
            for (var at = visible.Start + all[visible.Start..visible.End].TrimEnd(' ').Length; at < all.Length && all[at] == ' '; at++)
                behind++;
        }
        return text.Count(c => c == ' ') + behind;
    }

    /// <summary>Width in points of all[start..end], measured run by run.</summary>
    /// <summary>
    /// Where the text after a tab starts (catalog: text.tabs): at the next custom stop past the current position,
    /// left-aligned there, centered on it, ending at it (r) or with its decimal point at it (dec; text without one ends
    /// at the stop), never before the current position; past the last custom stop at the next default stop
    /// (multiples of defTabSz from the text area's left edge; measured with generated/text-tabs). A hanging first line
    /// stops at the paragraph's margin first.
    /// </summary>
    /// <param name="limit">Where the line ends: in an OpenDocument file's shape a stop beyond it is one at its end.</param>
    static double TabStop(ParagraphInput paragraph, string all, List<TextStyle> styles, int after, double x, double limit)
    {
        // A hanging first line has a stop at the paragraph's margin (measured: marL 60 pt, indent -40 pt).
        var margin = EffectiveMargin(paragraph);
        var open = paragraph.EndStyle.OpenDocument;
        if (paragraph.Indent < 0 && x < margin - 1e-6 && !open)
            return margin;
        foreach (var (said, align) in paragraph.TabStops)
        {
            if (said <= x + 1e-6)
                continue;
            var position = open ? Math.Max(x, Math.Min(said, limit)) : said;
            if (align == "l")
                return position;
            // The text the stop aligns: up to the next tab or line break.
            var end = after;
            while (end < all.Length && all[end] is not ('\t' or '\n'))
                end++;
            var width = Measure(all, styles, after, end);
            var start = align switch
            {
                "ctr" => position - width / 2,
                "dec" => all.IndexOf('.', after, end - after) is var point and >= 0 ? position - Measure(all, styles, after, point) : position - width,
                _ => position - width,
            };
            return Math.Max(x, start);
        }
        var tab = paragraph.DefaultTabSize <= 0 ? 72 : paragraph.DefaultTabSize;
        if (!open)
            return (Math.Floor(x / tab + 1e-9) + 1) * tab;
        // Left of the margin the next but one is taken (measured with LibreOffice: a margin of 4 cm and first lines 1 to 3.9 cm left of it).
        var from = paragraph.StopsFrom ?? paragraph.MarginLeft;
        return Math.Max(x, Math.Min(limit, from + (Math.Truncate((x - from) / tab + 1e-9) + 1) * tab));
    }

    /// <summary>
    /// The kerning between the characters before and at <paramref name="at"/> when both are of one face and size:
    /// PowerPoint kerns across break opportunities too (measured: the pair "-J" of "IT-Jobs"), and across its runs whatever else
    /// differs between them (measured with "To" in two runs that differ in one of 30 properties: color, lines, language, link, effects …), as well as
    /// between the large and the small capitals of a text, by the size of the first of the two (measured in three fonts at 14 and 30 pt).
    /// </summary>
    static double KerningAcross(string all, List<TextStyle> styles, int at)
    {
        if (at <= 0 || at >= all.Length || !styles[at].Kerning || styles[at].Inline != null
            || char.IsSurrogate(all[at - 1]) || char.IsSurrogate(all[at]) || all[at - 1] is '\n' or '\t' || all[at] is '\n' or '\t')
            return 0;
        var (before, style) = (styles[at - 1], styles[at]);
        if (!ReferenceEquals(before, style) && (style.OpenDocument || !before.Kerning || before.Inline != null || !before.Font.Equals(style.Font)
            || Math.Abs(Full(before) - Full(style)) > 1e-6 || before.BaselineShift != style.BaselineShift))
            return 0;
        return before.Advances(all.Substring(at - 1, 2), true)[0] - before.Advances(all.Substring(at - 1, 1), true)[0];
        static double Full(TextStyle style) => style.SmallCapitals ? style.Size / 0.8 : style.Size;
    }

    static double Measure(string all, List<TextStyle> styles, int start, int end)
    {
        double width = 0;
        var runStart = start;
        for (var i = start + 1; i <= end; i++)
        {
            if (i < end && ReferenceEquals(styles[i], styles[runStart]))
                continue;
            var style = styles[runStart];
            var text = all[runStart..i];
            width += style.Inline is { } inline ? inline.Width * text.Length : style.Width(text, style.Kerning);
            if (i < end)
                width += KerningAcross(all, styles, i);
            runStart = i;
        }
        return width;
    }
}
