using System.Buffers.Binary;
using System.Collections.Concurrent;
using HarfBuzzSharp;
using Buffer = HarfBuzzSharp.Buffer;

namespace FreeSlate.Text;

/// <summary>A shaped glyph: id, UTF-16 index of its cluster, advance and kerning to the next glyph, offsets (em).</summary>
public readonly record struct ShapedGlyph(uint Id, int Cluster, double Advance, double Kerning, double OffsetX, double OffsetY);

/// <summary>
/// A loaded font file: the vertical metrics PowerPoint's line model needs and a HarfBuzz font for shaping.
/// Advances are measured unhinted in font units. Kerning comes from the legacy 'kern' table, as in PowerPoint
/// (GDI kerning pairs, measured with the text-snap deck); fonts without one are kerned from GPOS only where
/// PowerPoint lays them out as OpenType fonts (PostScript and variable fonts).
/// </summary>
public sealed class FontData : IDisposable
{
    static readonly Feature[] NoLigaturesNoKerning = Parse("-liga", "-clig", "-kern");
    static readonly Feature[] NoLigatures = Parse("-liga", "-clig");
    static readonly Feature[] NoAlternatesNoKerning = Parse("-liga", "-clig", "-calt", "-kern");

    readonly Blob blob;
    readonly Face face;
    readonly Font font;
    /// <summary>
    /// The widths of texts measured (see Width, LayoutWidth), so many of each kind at most: an editor measures new texts
    /// with every keystroke, which would stay otherwise. How many were added since they were cleared last.
    /// </summary>
    readonly ConcurrentDictionary<(string, bool), double> widths = new();
    readonly ConcurrentDictionary<(string, double, bool, double), double> layoutWidths = new();
    int widthsAdded, layoutWidthsAdded;
    const int WidthsCapacity = 1 << 13;
    readonly Dictionary<uint, short>? kerningPairs;
    readonly ConcurrentDictionary<uint, string> outlines = new();
    readonly ConcurrentDictionary<(uint Glyph, bool Bold, bool Italic), string> imitated = new();

    /// <summary>
    /// The texts shaped last (see GlyphsWithFeatures), the most recent first, with at most so many glyphs in all: a page
    /// laid out and drawn again (in an editor after a keystroke) shapes the texts it shaped before.
    /// </summary>
    readonly Dictionary<ShapeKey, LinkedListNode<(ShapeKey Key, ShapedGlyph[] Glyphs)>> shaped = [];
    readonly LinkedList<(ShapeKey Key, ShapedGlyph[] Glyphs)> shapedOrder = [];
    int shapedGlyphs;
    const int ShapedCapacity = 1 << 18;

    /// <summary>What GlyphsWithFeatures shapes a text with; the features compared one by one.</summary>
    readonly record struct ShapeKey(string Text, IReadOnlyList<string> Features, bool RightToLeft, string? Language, string? Before, string? After)
    {
        public bool Equals(ShapeKey other) =>
            Text == other.Text && RightToLeft == other.RightToLeft && Language == other.Language && Before == other.Before && After == other.After
            && (ReferenceEquals(Features, other.Features) || Features.SequenceEqual(other.Features));

        public override int GetHashCode() => HashCode.Combine(Text, RightToLeft, Language, Before, After, Features.Count);
    }

    /// <param name="index">The face's place in a font collection (.ttc).</param>
    public FontData(string path, string family, int index = 0) : this(File.ReadAllBytes(path), path, family, index, inMemory: false)
    {
    }

    /// <summary>A font that exists in memory only (embedded in the presentation); <paramref name="name"/> stands for its path.</summary>
    public FontData(byte[] data, string name, string family) : this(data, name, family, 0, inMemory: true)
    {
    }

    /// <summary>A named instance of a variable font file, its axes set to <paramref name="variations"/> (see FontFace.Variations).</summary>
    public FontData(string path, string family, int index, IReadOnlyList<(string Axis, float Value)> variations)
        : this(File.ReadAllBytes(path), path, family, index, inMemory: false, variations: variations)
    {
    }

    FontData(byte[] data, string path, string family, int index, bool inMemory, double advanceExtra = 0, float weight = 0,
        IReadOnlyList<(string Axis, float Value)>? variations = null, Fonts.FontMetrics? original = null, Fonts.MetricTwin? twin = null, double advanceFactor = 1)
    {
        Path = path;
        Family = family;
        Index = index;
        standing = original;
        standingAs = twin;
        hhea = new(ReadHhea);
        eastAsian = new(ReadEastAsian);
        typo = new(ReadTypo);
        serif = new(ReadSerif);
        pairNames = new(PairNames);
        memory = inMemory ? data : null;
        this.advanceExtra = advanceExtra;
        this.advanceFactor = advanceFactor;
        var offset = data.Length > 12 && data[0] == 't' && data[1] == 't' && data[2] == 'c' && data[3] == 'f'
            ? (int)BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(12 + 4 * index))
            : 0;
        var tables = new Dictionary<string, int>();
        var count = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(offset + 4));
        for (var i = 0; i < count; i++)
        {
            var record = offset + 12 + i * 16;
            var tag = System.Text.Encoding.ASCII.GetString(data, record, 4);
            tables[tag] = (int)BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(record + 8));
            tableLengths[tag] = (int)BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(record + 12));
        }
        tableOffsets = tables;

        UnitsPerEm = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(tables["head"] + 18));
        hinted = (BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(tables["head"] + 16)) & 0x14) != 0 && !tables.ContainsKey("LTSH");
        double ascent, descent, lineGap = 0;
        double winAscent, winDescent;
        if (tables.TryGetValue("hhea", out var hheaOffset))
        {
            winAscent = BinaryPrimitives.ReadInt16BigEndian(data.AsSpan(hheaOffset + 4));
            winDescent = -BinaryPrimitives.ReadInt16BigEndian(data.AsSpan(hheaOffset + 6));
        }
        else
        {
            (winAscent, winDescent) = (0.8, 0.2);
        }
        if (tables.TryGetValue("OS/2", out var os2))
        {
            winAscent = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(os2 + 74));
            winDescent = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(os2 + 76));
            var selection = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(os2 + 62));
            var useTypo = (selection & 0x80) != 0;
            ascent = useTypo ? BinaryPrimitives.ReadInt16BigEndian(data.AsSpan(os2 + 68)) : BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(os2 + 74));
            descent = useTypo ? -BinaryPrimitives.ReadInt16BigEndian(data.AsSpan(os2 + 70)) : BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(os2 + 76));
            lineGap = useTypo ? BinaryPrimitives.ReadInt16BigEndian(data.AsSpan(os2 + 72)) : 0;
        }
        else
        {
            ascent = BinaryPrimitives.ReadInt16BigEndian(data.AsSpan(tables["hhea"] + 4));
            descent = -BinaryPrimitives.ReadInt16BigEndian(data.AsSpan(tables["hhea"] + 6));
        }
        // A metric twin standing in for another font takes that font's line metrics, in its own units (see Fonts.MetricTwins).
        if (original != null)
        {
            var scale = (UnitsPerEm == 0 ? 1000 : UnitsPerEm) / (double)original.UnitsPerEm;
            (winAscent, winDescent) = (original.WinAscent * scale, original.WinDescent * scale);
            (ascent, descent, lineGap) = original.UseTypoMetrics
                ? (original.TypoAscender * scale, -original.TypoDescender * scale, original.TypoLineGap * scale)
                : (winAscent, winDescent, 0);
        }
        // The typo line gap goes above the text.
        var gapAbove = Math.Max(0, lineGap);
        AscentRatio = ascent + descent > 0 ? (gapAbove + ascent) / (gapAbove + ascent + descent) : 0.8;
        UnitsPerEm = UnitsPerEm == 0 ? 1000 : UnitsPerEm;
        Ascent = ascent / UnitsPerEm;
        Descent = descent / UnitsPerEm;
        LineGap = Math.Max(0, lineGap) / UnitsPerEm;
        WinAscent = winAscent / UnitsPerEm;
        WinDescent = winDescent / UnitsPerEm;
        Highest = BinaryPrimitives.ReadInt16BigEndian(data.AsSpan(tables["head"] + 42)) / (double)UnitsPerEm;

        kerningPairs = tables.TryGetValue("kern", out var kernOffset) ? ReadKerning(data, kernOffset) : null;
        IsPostScript = tables.ContainsKey("CFF ") || tables.ContainsKey("CFF2");
        // A static twin of a variable font is laid out as that one would be (MetricTwin.OpenType).
        openType = IsPostScript || tables.ContainsKey("fvar") || twin?.OpenType == true;
        gposKerning = kerningPairs == null && openType && tables.ContainsKey("GPOS");
        IsColor = tables.ContainsKey("COLR") || tables.ContainsKey("CBDT") || tables.ContainsKey("sbix") || tables.ContainsKey("SVG ");
        if (tables.TryGetValue("OS/2", out var styleTable) && styleTable + 64 <= data.Length)
        {
            weightClass = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(styleTable + 4));
            var selection = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(styleTable + 62));
            (BoldFlag, italicFlag) = ((selection & 0x20) != 0, (selection & 1) != 0);
        }
        if (tables.TryGetValue("post", out var post) && post + 12 <= data.Length)
        {
            UnderlinePosition = -BinaryPrimitives.ReadInt16BigEndian(data.AsSpan(post + 8)) / (double)UnitsPerEm;
            UnderlineThickness = BinaryPrimitives.ReadInt16BigEndian(data.AsSpan(post + 10)) / (double)UnitsPerEm;
            FixedPitch = post + 16 <= data.Length && BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(post + 12)) != 0;
        }
        if (tables.TryGetValue("OS/2", out var capTable) && capTable + 90 <= data.Length
            && BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(capTable)) >= 2 && BinaryPrimitives.ReadInt16BigEndian(data.AsSpan(capTable + 88)) is > 0 and var cap)
            CapHeight = cap / (double)UnitsPerEm;
        if (tables.TryGetValue("OS/2", out var os2Table) && os2Table + 30 <= data.Length)
        {
            StrikeoutThickness = BinaryPrimitives.ReadInt16BigEndian(data.AsSpan(os2Table + 26)) / (double)UnitsPerEm;
            StrikeoutPosition = BinaryPrimitives.ReadInt16BigEndian(data.AsSpan(os2Table + 28)) / (double)UnitsPerEm;
            double Em(int offset) => BinaryPrimitives.ReadInt16BigEndian(data.AsSpan(os2Table + offset)) / (double)UnitsPerEm;
            (SubscriptSize, SubscriptOffset, SuperscriptSize, SuperscriptOffset) = (Em(12), Em(16), Em(20), Em(24));
            AverageWidth = Em(2);
        }
        // A twin standing in takes the other font's values, and where that one states none, what it would get itself.
        if (original != null)
        {
            double Units(int value) => value / (double)original.UnitsPerEm;
            (UnderlinePosition, UnderlineThickness) = (-Units(original.UnderlinePosition), Units(original.UnderlineThickness));
            (StrikeoutPosition, StrikeoutThickness) = (Units(original.StrikeoutPosition), Units(original.StrikeoutSize));
            (SubscriptSize, SubscriptOffset, SuperscriptSize, SuperscriptOffset) =
                (Units(original.SubscriptSize), Units(original.SubscriptOffset), Units(original.SuperscriptSize), Units(original.SuperscriptOffset));
            (CapHeight, AverageWidth) = (original.CapHeight > 0 ? Units(original.CapHeight) : 0.7, Units(original.AverageWidth));
        }
        if (SuperscriptSize <= 0 || SubscriptSize <= 0)
            (SubscriptSize, SubscriptOffset, SuperscriptSize, SuperscriptOffset) = (0.65, 0.14, 0.65, 0.48);
        if (UnderlineThickness <= 0) (UnderlinePosition, UnderlineThickness) = (0.1, 0.05);
        if (StrikeoutThickness <= 0) (StrikeoutPosition, StrikeoutThickness) = (0.3, 0.05);

        blob = inMemory ? NativeBlob(data) : Blob.FromFile(path);
        face = new Face(blob, index);
        font = new Font(face);
        font.SetScale(UnitsPerEm, UnitsPerEm);
        // A variable font's weight axis; an instance of it set to the weight asked for.
        var wght = new Tag('w', 'g', 'h', 't');
        if (face.TryFindVariationAxis(wght, out var axis))
        {
            WeightAxis = (axis.MinValue, axis.DefaultValue, axis.MaxValue);
            if (weight > 0)
            {
                Weight = Math.Clamp(weight, axis.MinValue, axis.MaxValue);
                font.SetVariations([new Variation { Tag = wght, Value = Weight }]);
            }
        }
        if (variations != null)
        {
            Variations = variations;
            font.SetVariations([.. variations.Select(v => new Variation { Tag = new Tag(v.Axis[0], v.Axis[1], v.Axis[2], v.Axis[3]), Value = v.Value })]);
        }
    }

    /// <summary>
    /// A blob of a font in memory, in native memory of its own: HarfBuzz reads a font when first used, and the managed
    /// array HarfBuzzSharp's Blob.FromStream points to may have been moved by the garbage collector by then (an embedded
    /// font then had no glyphs at all and its text fell back to another font).
    /// </summary>
    static Blob NativeBlob(byte[] data)
    {
        var memory = System.Runtime.InteropServices.Marshal.AllocHGlobal(Math.Max(1, data.Length));
        System.Runtime.InteropServices.Marshal.Copy(data, 0, memory, data.Length);
        return new Blob(memory, data.Length, MemoryMode.ReadOnly, () => System.Runtime.InteropServices.Marshal.FreeHGlobal(memory));
    }

    readonly Dictionary<string, int> tableOffsets;
    readonly Dictionary<string, int> tableLengths = new();
    readonly byte[]? memory;

    /// <summary>The font's bytes where it is held in memory (a document's embedded font), else null: it is the file at Path.</summary>
    public ReadOnlyMemory<byte>? Memory
    {
        get
        {
            if (memory == null)
                return null;
            return memory;
        }
    }

    /// <summary>The bytes of a font table (read from the file again), or null when the font has none.</summary>
    public byte[]? Table(string tag)
    {
        if (!tableOffsets.TryGetValue(tag, out var offset) || !tableLengths.TryGetValue(tag, out var length))
            return null;
        if (memory != null)
            return memory.AsSpan(offset, length).ToArray();
        using var stream = File.OpenRead(Path);
        stream.Position = offset;
        var bytes = new byte[length];
        stream.ReadExactly(bytes);
        return bytes;
    }

    /// <summary>The glyph for a character, or 0 when the font has none.</summary>
    public uint GlyphFor(int codepoint) => font.TryGetGlyph((uint)codepoint, out var glyph) ? glyph : 0;

    // A non-embedded vertical CIDFont uses a system face. Its default
    // Unicode glyph can differ from the vertical form of the same scalar.
    // PDF still supplies all advances and origins. Shape just this code.
    internal uint VerticalGlyph(int scalar)
    {
        if (!System.Text.Rune.IsValid(scalar) || !tableOffsets.ContainsKey("GSUB")) return 0;
        using var buffer = new Buffer();
        buffer.AddUtf16(char.ConvertFromUtf32(scalar));
        buffer.GuessSegmentProperties();
        buffer.Direction = Direction.TopToBottom;
        // A combining mark can be an individual CID. Never synthesize a
        // dotted circle for a mark at the start of this one-code buffer.
        buffer.Flags |= BufferFlags.DoNotInsertDottedCircle;
        font.Shape(buffer, NoLigaturesNoKerning);
        var glyphs = buffer.GlyphInfos;
        return glyphs.Length == 1 ? glyphs[0].Codepoint : 0;
    }

    /// <summary>Whether the font has a 'kern' table.</summary>
    public bool HasKernTable => kerningPairs != null;

    /// <summary>
    /// Whether the font's GPOS table kerns Latin text: a 'kern' feature with lookups in the default language system of
    /// the Latin script, else of the default script (Tahoma kerns only Arabic by GPOS).
    /// </summary>
    public bool HasGposKerning => hasGposKerning ??= GposKerningFeature(Table("GPOS"));

    bool? hasGposKerning;

    static bool GposKerningFeature(byte[]? gpos)
    {
        if (gpos == null || gpos.Length < 10)
            return false;
        int U16(int at) => at >= 0 && at + 2 <= gpos.Length ? BinaryPrimitives.ReadUInt16BigEndian(gpos.AsSpan(at)) : 0;
        bool Tag(int at, string tag) => at >= 0 && at + 4 <= gpos.Length && gpos[at] == tag[0] && gpos[at + 1] == tag[1] && gpos[at + 2] == tag[2] && gpos[at + 3] == tag[3];
        var (scripts, features) = (U16(4), U16(6));
        var script = 0;
        foreach (var wanted in (string[])["latn", "DFLT"])
        {
            for (var i = 0; i < U16(scripts) && script == 0; i++)
            {
                if (Tag(scripts + 2 + 6 * i, wanted))
                    script = scripts + U16(scripts + 2 + 6 * i + 4);
            }
            if (script != 0)
                break;
        }
        if (script == 0 || U16(script) == 0)
            return false;
        var langSys = script + U16(script);
        for (var k = 0; k < U16(langSys + 4); k++)
        {
            var record = features + 2 + 6 * U16(langSys + 6 + 2 * k);
            if (Tag(record, "kern") && U16(features + U16(record + 4) + 2) > 0)
                return true;
        }
        return false;
    }

    /// <summary>A glyph's advance in font units.</summary>
    public int GlyphAdvance(uint glyph) => font.GetHorizontalGlyphAdvance(glyph);

    /// <summary>A glyph's ink box in font units (x right, y up): left, bottom, right, top.</summary>
    public (int Left, int Bottom, int Right, int Top) GlyphBox(uint glyph) =>
        font.TryGetGlyphExtents(glyph, out var e) ? (e.XBearing, e.YBearing + e.Height, e.XBearing + e.Width, e.YBearing) : (0, 0, 0, 0);

    /// <summary>The face's place in its font collection.</summary>
    public int Index { get; }

    public string Path { get; }

    /// <summary>The family name as used in CSS.</summary>
    public string Family { get; }

    public int UnitsPerEm { get; }

    /// <summary>
    /// Share of the line height above the baseline at single spacing: with the typo metrics if the font sets
    /// USE_TYPO_METRICS, the line gap above the ascent, (gap + ascent) / (gap + ascent + descent); else the Windows
    /// metrics, ascent / (ascent + descent) (measured against PowerPoint: Gabriola, whose gap is 0.7 em, sits 6 pt
    /// lower at 40 pt than without its gap; Bahnschrift and Cambria Math 1.5 pt).
    /// </summary>
    public double AscentRatio { get; }

    /// <summary>Ascent and descent in em from the same metrics as <see cref="AscentRatio"/> (chart text boxes use them).</summary>
    public double Ascent { get; }

    public double Descent { get; }

    /// <summary>The typo line gap in em when the font sets USE_TYPO_METRICS, else 0.</summary>
    public double LineGap { get; }

    /// <summary>Color fonts (COLR, CBDT, sbix, SVG): their glyphs are left to the browser.</summary>
    public bool IsColor { get; }

    /// <summary>Fonts with PostScript outlines (CFF), which PowerPoint kerns and emboldens otherwise than TrueType fonts.</summary>
    public bool IsPostScript { get; }

    /// <summary>
    /// What simulated bold adds to every glyph's advance of a PostScript font, in em; PowerPoint draws the glyphs
    /// themselves as they are (measured with an embedded CFF font: 0.027 em per character, spaces too, from 40 to
    /// 48 pt). TrueType fonts are emboldened, and their advances are those Windows makes (<see cref="Emboldened"/>).
    /// </summary>
    public const double WidenedBold = 0.027;

    /// <summary>
    /// The same font with <paramref name="extra"/> em added to every glyph's advance: simulated bold, PowerPoint's of PostScript
    /// fonts (<see cref="WidenedBold"/>) and Word's, a font unit (FontResolver).
    /// </summary>
    public FontData Widened(double extra) => new(memory ?? File.ReadAllBytes(Path), Path, Family, Index, memory != null, extra, Weight, Variations, standing, standingAs);

    /// <summary>
    /// The same font with the advances Windows gives it where it makes up its bold, which PowerPoint sets such text by: every glyph a font
    /// unit wider, spaces too; where the font says that its instructions may change advances (head flags, bits 2 and 4), has no LTSH table that
    /// tells from which size on they do not, and is not fixed pitch, each is a fiftieth of the em smaller first, rounded to whole units: bold
    /// Calibri Light is set two percent closer than the light is, bold Lucida Sans Unicode as wide. Glyphs without a width stay so (measured with
    /// Windows' own GetCharWidth32 for 151 families without a bold face and 111 letters, right in all of them for 139 and to a unit for the others,
    /// and in PowerPoint's pictures of 16 of these families from 12 to 72 points).
    /// </summary>
    public FontData Emboldened() => new(memory ?? File.ReadAllBytes(Path), Path, Family, Index, memory != null, 1.0 / UnitsPerEm, Weight, Variations, standing, standingAs,
        hinted && !FixedPitch ? (UnitsPerEm - UnitsPerEm / 50) / (double)UnitsPerEm : 1);

    /// <summary>Whether the font's instructions may change its advances at every size (see <see cref="Emboldened"/>).</summary>
    readonly bool hinted;

    /// <summary>What every glyph's advance has been made wider by (<see cref="Widened"/>), in em; 0 for the font as it is.</summary>
    public double AdvanceExtra => advanceExtra;

    /// <summary>
    /// The font's weight as Windows lists it: the OS/2 weight class (400 regular, 700 bold; 400 where the font states none), for
    /// an instance of a variable font the weight it is set to.
    /// </summary>
    public int WeightClass
    {
        get
        {
            foreach (var (axis, value) in Variations ?? [])
            {
                if (axis == "wght")
                    return (int)Math.Round(value);
            }
            return Weight > 0 ? (int)Math.Round(Weight) : weightClass;
        }
    }

    readonly int weightClass = 400;

    /// <summary>Whether the font calls itself bold (OS/2 fsSelection, bit 5), which is what keeps Windows from emboldening it.</summary>
    public bool BoldFlag { get; }

    /// <summary>Whether the letters are italic by themselves: the font calls itself so (OS/2 fsSelection, bit 0), or its instance is set so.</summary>
    public bool IsItalic => italicFlag || Variations?.Any(v => v.Axis is "ital" or "slnt" && v.Value != 0) == true;

    readonly bool italicFlag;

    /// <summary>The weight axis (wght) of a variable font: its lowest, default and highest weight; null for other fonts.</summary>
    public (float Min, float Default, float Max)? WeightAxis { get; }

    /// <summary>The weight this instance of a variable font is set to; 0 for the default instance.</summary>
    public float Weight { get; }

    /// <summary>
    /// The axis values of a named instance of a variable font (see FontFace.Variations), which the browser is given with
    /// the text it draws; null for a file's default instance and its bold (see Weighted).
    /// </summary>
    public IReadOnlyList<(string Axis, float Value)>? Variations { get; }

    /// <summary>Which instance of the font file this is ("" for the default one), for what tells instances apart.</summary>
    public string Instance => Variations != null
        ? string.Join(',', Variations.Select(v => v.Axis + "=" + v.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)))
        : Weight > 0 ? "wght=" + Weight.ToString(System.Globalization.CultureInfo.InvariantCulture) : "";

    /// <summary>The values the axes of this instance of a variable font are set to, the others standing at their defaults; none for the default one.</summary>
    public IReadOnlyList<(string Axis, float Value)> Axes => Variations ?? (Weight > 0 ? [("wght", Weight)] : []);

    /// <summary>The same variable font set to another weight (wght axis).</summary>
    public FontData Weighted(float weight) => new(memory ?? File.ReadAllBytes(Path), Path, Family, Index, memory != null, advanceExtra, weight, null, standing, standingAs, advanceFactor);

    /// <summary>
    /// The same font standing in for another (a metric twin, see Fonts.MetricTwins): its own glyphs, advances and kerning, the
    /// other's line metrics, underline, strikeout, subscripts and superscripts where they are known (<paramref name="original"/>,
    /// else its own, made to the other's), and the features the other lacks left out (<paramref name="twin"/>).
    /// </summary>
    public FontData StandingFor(Fonts.FontMetrics? original, Fonts.MetricTwin twin) =>
        new(memory ?? File.ReadAllBytes(Path), Path, Family, Index, memory != null, advanceExtra, Weight, Variations, original, twin, advanceFactor);

    /// <summary>The metrics of the font this one stands in for (see StandingFor), else null.</summary>
    readonly Fonts.FontMetrics? standing;

    /// <summary>What this font is as a stand-in (see StandingFor), else null.</summary>
    readonly Fonts.MetricTwin? standingAs;

    /// <summary>The ligature features to shape without where this font stands in for one that has none of them (MetricTwin.Without).</summary>
    Feature[] Lacking => lacking ??= standingAs?.Without is { Length: > 0 } without ? Parse([.. without.Split(' ').Select(tag => "-" + tag)]) : [];

    Feature[]? lacking;

    // PostScript and variable fonts, which PowerPoint lays out as OpenType fonts: without a 'kern' table they are kerned
    // from GPOS (measured with an embedded CFF font, an embedded variable font, Bahnschrift, Segoe UI Variable and
    // Sitka) and contextual alternates apply (Cascadia Code's calt ligatures). Static TrueType fonts are kerned only from
    // their 'kern' table (Gabriola, Javanese Text, Yu Mincho: GPOS pairs, but not kerned) and take no contextual
    // alternates in simple scripts (Segoe Script's x keeps its joining stroke).
    readonly bool openType;
    readonly bool gposKerning;
    readonly double advanceExtra;
    readonly double advanceFactor;

    /// <summary>A glyph's advance in em, with what simulated bold makes of it (see <see cref="Widened"/> and <see cref="Emboldened"/>).</summary>
    double Advance(int units) => units == 0 ? 0 : (advanceFactor == 1 ? units : Math.Floor(units * advanceFactor + 0.5)) / UnitsPerEm + advanceExtra;

    /// <summary>Height of the capitals (OS/2 sCapHeight) in em; 0.7 when the font does not say.</summary>
    public double CapHeight { get; } = 0.7;

    /// <summary>Underline offset below the baseline and thickness (post table), in em.</summary>
    /// <summary>The average width of the font's characters in em (OS/2 xAvgCharWidth).</summary>
    public double AverageWidth { get; }

    /// <summary>Whether all the font's glyphs are equally wide (post isFixedPitch), as Courier New's.</summary>
    public bool FixedPitch { get; }

    public double UnderlinePosition { get; }

    public double UnderlineThickness { get; }

    /// <summary>Strikeout offset above the baseline and thickness (OS/2 table), in em.</summary>
    public double StrikeoutPosition { get; }

    public double StrikeoutThickness { get; }

    /// <summary>
    /// The size of sub- and superscripts and how far below and above the baseline they stand (OS/2 ySubscriptYSize,
    /// ySubscriptYOffset, ySuperscriptYSize, ySuperscriptYOffset), in em.
    /// </summary>
    public double SubscriptSize { get; }

    public double SubscriptOffset { get; }

    public double SuperscriptSize { get; }

    public double SuperscriptOffset { get; }

    /// <summary>GDI's ascent and descent (OS/2 usWinAscent/usWinDescent) in em; metafile text is placed with them.</summary>
    public double WinAscent { get; }

    public double WinDescent { get; }

    /// <summary>How far the highest of the font's glyphs reaches above the baseline, in ems.</summary>
    public double Highest { get; }

    (int Ascent, int Descent)[]? vdmx;

    /// <summary>
    /// GDI's ascent and descent in whole pixels (tmAscent, tmDescent) of the font realized at <paramref name="ppem"/>
    /// pixels per em (lfHeight = −ppem): the VDMX record of the size where the font has one for the Windows ANSI
    /// character set and a 1:1 device, else usWinAscent and usWinDescent scaled and rounded (measured with GDI's
    /// GetTextMetrics: Arial, Times New Roman, Courier New, Segoe UI and Verdana by their VDMX, Calibri and Cambria
    /// without one rounded, Tahoma's VDMX for all glyphs (bCharSet 0) not used). Of a size between two whole ones, as a
    /// metafile's text has where it is played larger or smaller, the record is the nearer one's, and what is scaled is the size itself.
    /// </summary>
    public (int Ascent, int Descent) GdiMetrics(double ppem)
    {
        // A font standing in for another has that one's win metrics, which its own VDMX does not describe, unless it
        // carries the other's (MetricTwin.DeviceLines).
        vdmx ??= standing != null && standingAs?.DeviceLines != true ? [] : ReadVdmx();
        if ((int)Math.Floor(ppem + 0.5) is > 0 and var whole && whole < vdmx.Length && vdmx[whole] is { Ascent: > 0 } record)
            return record;
        return ((int)Math.Floor(WinAscent * ppem + 0.5), (int)Math.Floor(WinDescent * ppem + 0.5));
    }

    /// <summary>
    /// Whether Windows smooths the font from top to bottom too at a size in pixels (the table "gasp": symmetric smoothing); a font that
    /// does not say is smoothed across only.
    /// </summary>
    internal bool Smooths(int ppem)
    {
        gasp ??= Table("gasp") ?? [];
        for (var at = 4; at + 4 <= gasp.Length; at += 4)
            if (ppem <= BinaryPrimitives.ReadUInt16BigEndian(gasp.AsSpan(at)))
                return (BinaryPrimitives.ReadUInt16BigEndian(gasp.AsSpan(at + 2)) & 8) != 0;
        return false;
    }

    byte[]? gasp;

    (int Ascent, int Descent)[] ReadVdmx()
    {
        var records = new (int Ascent, int Descent)[256];
        var table = Table("VDMX");
        if (table == null || table.Length < 6)
            return records;
        var ratios = BinaryPrimitives.ReadUInt16BigEndian(table.AsSpan(4));
        for (var i = 0; i < ratios && 6 + 4 * ratios + 2 * (i + 1) <= table.Length; i++)
        {
            var ratio = table.AsSpan(6 + 4 * i, 4);
            // Ranges for all glyphs (character set 0) are not GDI's; a range of 0:0:0 fits any device.
            if (ratio[0] == 0 || !(ratio[1] == 0 && ratio[2] == 0 && ratio[3] == 0 || ratio[1] == 1 && ratio[2] <= 1 && ratio[3] >= 1))
                continue;
            var group = BinaryPrimitives.ReadUInt16BigEndian(table.AsSpan(6 + 4 * ratios + 2 * i));
            if (group + 4 > table.Length)
                break;
            var count = BinaryPrimitives.ReadUInt16BigEndian(table.AsSpan(group));
            for (var r = 0; r < count && group + 4 + 6 * (r + 1) <= table.Length; r++)
            {
                var entry = table.AsSpan(group + 4 + 6 * r, 6);
                var height = BinaryPrimitives.ReadUInt16BigEndian(entry);
                if (height < records.Length)
                    records[height] = (BinaryPrimitives.ReadInt16BigEndian(entry[2..]), -BinaryPrimitives.ReadInt16BigEndian(entry[4..]));
            }
            break;
        }
        return records;
    }

    /// <summary>Advance width of <paramref name="text"/> in em (multiply by the font size).</summary>
    public double Width(string text, bool kerning)
    {
        if (text.Length == 0)
            return 0;
        return Remembered(widths, ref widthsAdded, (text, kerning), key => Advances(key.Item1, key.Item2).Sum());
    }

    /// <summary>A width measured before, or measured now and kept (all cleared where so many were added, see WidthsCapacity).</summary>
    static double Remembered<TKey>(ConcurrentDictionary<TKey, double> cache, ref int added, TKey key, Func<TKey, double> measure) where TKey : notnull
    {
        if (cache.TryGetValue(key, out var width))
            return width;
        width = measure(key);
        if (cache.TryAdd(key, width) && Interlocked.Increment(ref added) > WidthsCapacity)
        {
            cache.Clear();
            Interlocked.Exchange(ref added, 0);
        }
        return width;
    }

    /// <summary>Advance of every UTF-16 code unit of <paramref name="text"/> in em; a cluster's advance goes to its first unit.</summary>
    public double[] Advances(string text, bool kerning) => Shape(text, kerning).Select(a => a.Advance + a.Kerning).ToArray();

    /// <summary>
    /// Advances in points as PowerPoint lays text out: glyph advance, kerning and letter spacing each rounded to
    /// 1/8 point (PowerPoint's 576 dpi master units), measured with the text-snap calibration deck.
    /// </summary>
    public double[] LayoutAdvances(string text, double size, bool kerning, double letterSpacing = 0)
    {
        var shaped = Shape(text, kerning);
        var result = new double[shaped.Length];
        for (var i = 0; i < shaped.Length; i++)
        {
            if (char.IsLowSurrogate(text[i]))
                continue;
            result[i] = MasterUnits(shaped[i].Advance * size) + shaped[i].Kerning * size + letterSpacing;
        }
        return result;
    }

    /// <summary>The width of <paramref name="text"/> in points from <see cref="LayoutAdvances"/>.</summary>
    public double LayoutWidth(string text, double size, bool kerning, double letterSpacing = 0) =>
        text.Length == 0 ? 0 : Remembered(layoutWidths, ref layoutWidthsAdded, (text, size, kerning, letterSpacing), key => LayoutAdvances(key.Item1, key.Item2, key.Item3, key.Item4).Sum());

    /// <summary>A length in points rounded to PowerPoint's master units (1/576 inch = 1/8 point).</summary>
    public static double MasterUnits(double points) => Math.Floor(points * 8 + 0.5) / 8;

    /// <summary>Per UTF-16 code unit: advance and kerning to the next glyph in em (a cluster's values go to its first unit).</summary>
    (double Advance, double Kerning)[] Shape(string text, bool kerning)
    {
        var result = new (double Advance, double Kerning)[text.Length];
        foreach (var glyph in Glyphs(text, kerning))
        {
            if (glyph.Cluster < result.Length)
            {
                result[glyph.Cluster].Advance += glyph.Advance;
                result[glyph.Cluster].Kerning += glyph.Kerning;
            }
        }
        return result;
    }

    /// <summary>
    /// The glyphs of <paramref name="text"/> without ligatures; kerning from the legacy 'kern' table (PostScript and
    /// variable fonts without one: from GPOS). Pieces of different scripts are shaped separately in logical order, so
    /// right-to-left pieces keep their own order inside a left-to-right line.
    /// </summary>
    public ShapedGlyph[] Glyphs(string text, bool kerning, bool rightToLeft = false)
    {
        // A right-to-left run (an odd bidi level) is shaped as one piece right to left: glyphs in visual order,
        // brackets mirrored.
        if (rightToLeft)
            return ShapePiece(text, kerning, rightToLeft: true);
        var pieces = Scripts.Split(text);
        if (pieces.Count <= 1)
            return ShapePiece(text, kerning);
        var result = new List<ShapedGlyph>();
        var offset = 0;
        foreach (var (piece, _, _) in pieces)
        {
            result.AddRange(ShapePiece(piece, kerning).Select(g => g with { Cluster = g.Cluster + offset }));
            offset += piece.Length;
        }
        return result.ToArray();
    }

    /// <summary>
    /// Whether the 'kern' table's pairs with a glyph count for a character. Windows names every glyph of a pair by one character, the last of
    /// those it stands for, a no-break space and a soft hyphen aside, which count as the blank and the hyphen: Calibri's hyphen as U+2010, so that
    /// nothing is kerned beside its hyphen-minus, Arial's as the hyphen-minus (measured with GetKerningPairs in 198 faces, 241 of the 242 glyphs of
    /// several characters in their pairs, and in PowerPoint's pictures of five of them, kerned beside hyphens, dashes, blanks and signs).
    /// </summary>
    bool Paired(uint glyph, string text, uint at)
    {
        if (at >= text.Length || char.IsSurrogate(text[(int)at]))
            return true;
        var c = text[(int)at] switch { '\u00A0' => ' ', '\u00AD' => '-', var other => other };
        return !pairNames.Value.TryGetValue(glyph, out var name) || name == c;
    }

    /// <summary>By which character Windows names each glyph that stands for several (see <see cref="Paired"/>).</summary>
    readonly Lazy<Dictionary<uint, char>> pairNames;

    Dictionary<uint, char> PairNames()
    {
        var (names, several) = (new Dictionary<uint, char>(), new HashSet<uint>());
        for (var c = '\uFFFF'; c >= ' '; c--)
        {
            if (c is not ('\u00A0' or '\u00AD') && !char.IsSurrogate(c) && font.TryGetGlyph(c, out var glyph) && glyph != 0 && !names.TryAdd(glyph, c))
                several.Add(glyph);
        }
        return names.Where(n => several.Contains(n.Key)).ToDictionary();
    }

    ShapedGlyph[] ShapePiece(string text, bool kerning, bool rightToLeft = false)
    {
        if (text.Length == 0)
            return [];
        using var buffer = new Buffer();
        buffer.AddUtf16(text);
        buffer.GuessSegmentProperties();
        if (rightToLeft)
            buffer.Direction = Direction.RightToLeft;
        var simple = buffer.Script == Script.Latin || buffer.Script == Script.Greek || buffer.Script == Script.Cyrillic
            || buffer.Script == Script.Common || buffer.Script == Script.Inherited;
        font.Shape(buffer, !openType && simple ? NoAlternatesNoKerning : NoLigaturesNoKerning);
        var infos = buffer.GlyphInfos;
        var positions = buffer.GlyphPositions;
        // GPOS kerning: what shaping with the 'kern' feature changes in each advance.
        GlyphPosition[]? kerned = null;
        if (kerning && gposKerning)
        {
            using var withKerning = new Buffer();
            withKerning.AddUtf16(text);
            withKerning.GuessSegmentProperties();
            if (rightToLeft)
                withKerning.Direction = Direction.RightToLeft;
            font.Shape(withKerning, NoLigatures);
            kerned = withKerning.GlyphPositions.Length == positions.Length ? withKerning.GlyphPositions : null;
        }
        var result = new ShapedGlyph[infos.Length];
        for (var i = 0; i < infos.Length; i++)
        {
            var kern = 0.0;
            if (kerning && kerningPairs != null && i + 1 < infos.Length
                && kerningPairs.TryGetValue(infos[i].Codepoint << 16 | infos[i + 1].Codepoint & 0xFFFF, out var value)
                && Paired(infos[i].Codepoint, text, infos[i].Cluster) && Paired(infos[i + 1].Codepoint, text, infos[i + 1].Cluster))
                kern = (double)value / UnitsPerEm;
            else if (kerned != null)
                kern = (double)(kerned[i].XAdvance - positions[i].XAdvance) / UnitsPerEm;
            result[i] = new ShapedGlyph(infos[i].Codepoint, (int)infos[i].Cluster, Advance(positions[i].XAdvance), kern,
                (double)positions[i].XOffset / UnitsPerEm, (double)positions[i].YOffset / UnitsPerEm);
        }
        return result;
    }

    /// <summary>
    /// The glyphs of <paramref name="text"/> shaped with exactly the OpenType features given ("kern", "-liga", …), in
    /// logical order for left-to-right text; advances and offsets in em include what GPOS positioning adds, Kerning
    /// stays 0. Word chooses its features itself (kerning by size, ligatures and contextual alternates by the run's
    /// settings), unlike PowerPoint (<see cref="Glyphs"/>).
    /// </summary>
    /// <param name="before">Text before this one that its first glyphs join (an Arabic word over several runs).</param>
    /// <param name="after">Text after this one that its last glyphs join.</param>
    public ShapedGlyph[] GlyphsWithFeatures(string text, IReadOnlyList<string> features, bool rightToLeft = false, string? language = null,
        string? before = null, string? after = null)
    {
        if (text.Length == 0)
            return [];
        var key = new ShapeKey(text, features, rightToLeft, language, before, after);
        lock (shapedOrder)
        {
            if (shaped.TryGetValue(key, out var known))
            {
                shapedOrder.Remove(known);
                shapedOrder.AddFirst(known);
                return known.Value.Glyphs;
            }
        }
        var glyphs = Shape(text, features, rightToLeft, language, before, after);
        lock (shapedOrder)
        {
            if (!shaped.ContainsKey(key))
            {
                var kept = key with { Features = [.. features] };
                shaped[kept] = shapedOrder.AddFirst((kept, glyphs));
                shapedGlyphs += glyphs.Length + 1;
                while (shapedGlyphs > ShapedCapacity && shapedOrder.Last is { } oldest)
                {
                    shapedOrder.RemoveLast();
                    shaped.Remove(oldest.Value.Key);
                    shapedGlyphs -= oldest.Value.Glyphs.Length + 1;
                }
            }
        }
        return glyphs;
    }

    ShapedGlyph[] Shape(string text, IReadOnlyList<string> features, bool rightToLeft, string? language, string? before, string? after)
    {
        var parsed = features.Select(f => Feature.TryParse(f, out var feature) ? feature : throw new ArgumentException(f)).ToArray();
        // A twin has no ligatures where the font it stands in for has none (Gelasio's fi for Georgia).
        if (Lacking is { Length: > 0 } off)
            parsed = [.. parsed.Where(f => !off.Any(o => o.Tag == f.Tag)), .. off];
        List<string> pieces = rightToLeft ? [text] : Scripts.Split(text).Select(p => p.Text).ToList();
        var result = new List<ShapedGlyph>();
        var offset = 0;
        for (var p = 0; p < pieces.Count; p++)
        {
            var piece = pieces[p];
            using var buffer = new Buffer();
            var own = FontFeaturesAlways(piece);
            var shaped = own ? NonJoining(piece) : piece;
            // The neighbors the piece joins shape it as context, outside its own glyphs.
            var (pre, post) = (p == 0 ? before ?? "" : "", p == pieces.Count - 1 ? after ?? "" : "");
            if (pre.Length + post.Length > 0)
                buffer.AddUtf16(pre + shaped + post, pre.Length, shaped.Length);
            else
                buffer.AddUtf16(shaped);
            buffer.GuessSegmentProperties();
            if (rightToLeft)
                buffer.Direction = Direction.RightToLeft;
            if (language != null)
                buffer.Language = new Language(language);
            font.Shape(buffer, own ? [.. parsed.Where(f => !OwnFeatures.Contains(f.Tag)), KernFeature] : parsed);
            var infos = buffer.GlyphInfos;
            var positions = buffer.GlyphPositions;
            for (var i = 0; i < infos.Length; i++)
            {
                result.Add(new ShapedGlyph(infos[i].Codepoint, (int)infos[i].Cluster - pre.Length + offset, Advance(positions[i].XAdvance), 0,
                    (double)positions[i].XOffset / UnitsPerEm, (double)positions[i].YOffset / UnitsPerEm));
            }
            offset += piece.Length;
        }
        return result.ToArray();
    }

    static readonly Feature KernFeature = Feature.TryParse("kern", out var kern) ? kern : throw new InvalidOperationException();

    /// <summary>The features Word leaves to the font in Arabic script (see <see cref="FontFeaturesAlways"/>).</summary>
    static readonly HashSet<Tag> OwnFeatures = new[] { "kern", "liga", "clig", "calt" }.Select(Tag.Parse).ToHashSet();

    /// <summary>
    /// Whether Word shapes the text with the font's own kerning, ligatures and contextual forms whatever its run's
    /// w:kern and w14:ligatures: Arabic script (measured with docx/local/csfeat-a and -b: Persian in Traditional Arabic
    /// as wide as shaped with the font's kern and liga features, with w:kern and without, "تم" in its ligature; the
    /// Latin letters of a w:rtl run stay unkerned, csfeat-d).
    /// </summary>
    public static bool FontFeaturesAlways(string text)
    {
        foreach (var rune in text.EnumerateRunes())
        {
            if (Scripts.Of(rune.Value) is { Script: "Arab" })
                return true;
        }
        return false;
    }

    /// <summary>Whether a character is a bidirectional control (marks, embeddings, overrides, isolates).</summary>
    public static bool IsBidiControl(char c) => c is '\u200E' or '\u200F' or >= '\u202A' and <= '\u202E' or >= '\u2066' and <= '\u2069';

    /// <summary>
    /// Arabic text as Word shapes it: its letters do not join across a bidirectional control, which ends Word's shaping
    /// run (measured with docx/external/libreoffice/extras-uiwriter/tdf104649: Persian words with a right-to-left mark
    /// after their prefix, 29 of 30 as wide as shaped apart, "حيرت\u200Fزده" 35.08 pt against 27.35 joined); each control
    /// becomes a zero width non-joiner, so that the text keeps its length.
    /// </summary>
    public static string NonJoining(string text)
    {
        if (!text.Any(IsBidiControl))
            return text;
        var chars = text.ToCharArray();
        for (var i = 0; i < chars.Length; i++)
        {
            if (IsBidiControl(chars[i]))
                chars[i] = '\u200C';
        }
        return new string(chars);
    }

    /// <summary>The kerning of a glyph pair in the legacy 'kern' table in em, 0 when there is none.</summary>
    public double LegacyKerning(uint left, uint right) =>
        kerningPairs != null && kerningPairs.TryGetValue(left << 16 | right & 0xFFFF, out var value) ? (double)value / UnitsPerEm : 0;

    /// <summary>The line metrics of the hhea table in em: ascender, descender (positive below) and line gap.</summary>
    public (double Ascender, double Descender, double LineGap) Hhea => hhea.Value;

    /// <summary>The hhea metrics, read once: every line's metrics ask for them (see Table, which reads the file).</summary>
    readonly Lazy<(double Ascender, double Descender, double LineGap)> hhea;

    (double Ascender, double Descender, double LineGap) ReadHhea()
    {
        if (standing is { } original)
            return (original.HheaAscender / (double)original.UnitsPerEm, -original.HheaDescender / (double)original.UnitsPerEm, original.HheaLineGap / (double)original.UnitsPerEm);
        var table = Table("hhea");
        return table == null || table.Length < 10
            ? (Ascent, Descent, LineGap)
            : (BinaryPrimitives.ReadInt16BigEndian(table.AsSpan(4)) / (double)UnitsPerEm, -BinaryPrimitives.ReadInt16BigEndian(table.AsSpan(6)) / (double)UnitsPerEm,
                BinaryPrimitives.ReadInt16BigEndian(table.AsSpan(8)) / (double)UnitsPerEm);
    }

    /// <summary>Whether the font has a glyph for the character; a twin's blank for a character that shows is none (see Blank).</summary>
    public bool HasGlyph(int c) => font.TryGetGlyph((uint)c, out var glyph) && glyph != 0 && !Blank(c, glyph);

    /// <summary>
    /// Whether this glyph of a font standing in is its blank for a character that shows: a twin keeps a character the original draws and
    /// no free font does at its width, without ink (Armenian in Arimo CF, the Roman numerals of Tinos CF, see Fonts.MetricTwins), where
    /// another font's glyph says more than a gap of the right width. Not so characters that show nothing, those of the private use area,
    /// which no other font draws alike, and a symbol font's own (Wingdings' flag is a blank in its twin).
    /// </summary>
    bool Blank(int c, uint glyph) =>
        standingAs != null && Shows(c) && !(c <= 0xFF && font.TryGetGlyph((uint)(0xF000 + c), out var symbol) && symbol == glyph)
        && font.TryGetGlyphExtents(glyph, out var extents) && extents.Width == 0 && extents.Height == 0;

    /// <summary>Whether a character has ink: not spaces, controls, format characters, fillers and variation selectors, nor the private use area.</summary>
    static bool Shows(int c) =>
        c > 0x20 && System.Text.Rune.IsValid(c)
        && c is not (0x034F or 0x115F or 0x1160 or 0x17B4 or 0x17B5 or 0x2800 or 0x3164 or 0xFFA0 or (>= 0x180B and <= 0x180F) or (>= 0xFE00 and <= 0xFE0F)
            or (>= 0xE0000 and <= 0xE0FFF))
        && System.Text.Rune.GetUnicodeCategory(new System.Text.Rune(c)) is not (System.Globalization.UnicodeCategory.SpaceSeparator
            or System.Globalization.UnicodeCategory.LineSeparator or System.Globalization.UnicodeCategory.ParagraphSeparator
            or System.Globalization.UnicodeCategory.Control or System.Globalization.UnicodeCategory.Format
            or System.Globalization.UnicodeCategory.PrivateUse);

    /// <summary>Whether the font has serifs by its PANOSE numbers: a Latin text face with a serif style of 2 to 10.</summary>
    public bool Serif => serif.Value;

    /// <summary>Whether the font has no serifs by its PANOSE numbers: a Latin text face with a serif style of 11 to 15.</summary>
    public bool SansSerif => Table("OS/2") is { Length: >= 42 } os2 && os2[32] == 2 && os2[33] is >= 11 and <= 15;

    readonly Lazy<bool> serif;

    bool ReadSerif()
    {
        var os2 = Table("OS/2");
        return os2 != null && os2.Length >= 42 && os2[32] == 2 && os2[33] is >= 2 and <= 10;
    }

    /// <summary>
    /// Whether the font is made for East Asian text: its OS/2 code page range names a Japanese, Chinese or Korean code
    /// page (JIS, GB 2312, Wansung, Big5, Johab).
    /// </summary>
    public bool EastAsian => eastAsian.Value;

    readonly Lazy<bool> eastAsian;

    bool ReadEastAsian()
    {
        var os2 = Table("OS/2");
        if (os2 == null || os2.Length < 82 || BinaryPrimitives.ReadUInt16BigEndian(os2) < 1)
            return false;
        var range = BinaryPrimitives.ReadUInt32BigEndian(os2.AsSpan(78));
        return (range & (0x1Fu << 17)) != 0;
    }

    /// <summary>
    /// The middle of the font's ideographic em box above the baseline, in em: half an em above the ideographic baseline
    /// of its BASE table (the Han, kana or default script's), else the middle of its win ascent and descent.
    /// </summary>
    public double EmMiddle => emMiddle ??= IdeographicBaseline() is { } ideographic ? ideographic + 0.5 : (WinAscent - WinDescent) / 2;

    double? emMiddle;

    /// <summary>The ideographic baseline of the BASE table's horizontal axis relative to the Roman one, in em, or null.</summary>
    double? IdeographicBaseline()
    {
        var table = Table("BASE");
        if (table == null || table.Length < 8)
            return null;
        try
        {
            int U16(int at) => BinaryPrimitives.ReadUInt16BigEndian(table.AsSpan(at));
            var axis = U16(4);
            if (axis == 0)
                return null;
            var (tagList, scriptList) = (axis + U16(axis), axis + U16(axis + 2));
            if (tagList == axis || scriptList == axis)
                return null;
            var tags = Enumerable.Range(0, U16(tagList)).Select(k => System.Text.Encoding.ASCII.GetString(table, tagList + 2 + 4 * k, 4)).ToList();
            var (ideo, romn) = (tags.IndexOf("ideo"), tags.IndexOf("romn"));
            if (ideo < 0)
                return null;
            var scripts = Enumerable.Range(0, U16(scriptList)).Select(k => (Tag: System.Text.Encoding.ASCII.GetString(table, scriptList + 2 + 6 * k, 4), Offset: scriptList + U16(scriptList + 6 + 6 * k))).ToList();
            foreach (var preferred in new[] { "hani", "kana", "DFLT" })
            {
                if (scripts.FirstOrDefault(s => s.Tag == preferred) is not { Tag: not null } script || U16(script.Offset) == 0)
                    continue;
                var values = script.Offset + U16(script.Offset);
                double Coordinate(int index) => BinaryPrimitives.ReadInt16BigEndian(table.AsSpan(values + U16(values + 4 + 2 * index) + 2));
                if (U16(values + 2) != tags.Count)
                    continue;
                return (Coordinate(ideo) - (romn >= 0 ? Coordinate(romn) : 0)) / UnitsPerEm;
            }
        }
        catch (ArgumentOutOfRangeException)
        {
        }
        return null;
    }

    /// <summary>
    /// How far above the baseline the middle of the square an East Asian letter fills lies, in em: what the typographic metrics say where they make up
    /// one em, as they do in East Asian fonts, else half of what Windows says its letters take more above the baseline than below.
    /// </summary>
    public double SquareMiddle => Typo is var (up, down, _, _) && Math.Abs(up + down - 1) < 0.02 ? (up - down) / 2 : (WinAscent - WinDescent) / 2;

    /// <summary>The OS/2 typographic metrics in em (ascender, descender positive below, line gap) and whether USE_TYPO_METRICS is set.</summary>
    public (double Ascender, double Descender, double LineGap, bool Use)? Typo => typo.Value;

    readonly Lazy<(double Ascender, double Descender, double LineGap, bool Use)?> typo;

    (double Ascender, double Descender, double LineGap, bool Use)? ReadTypo()
    {
        if (standing is { } original)
            return (original.TypoAscender / (double)original.UnitsPerEm, -original.TypoDescender / (double)original.UnitsPerEm,
                original.TypoLineGap / (double)original.UnitsPerEm, original.UseTypoMetrics);
        var os2 = Table("OS/2");
        if (os2 == null || os2.Length < 78)
            return null;
        var selection = BinaryPrimitives.ReadUInt16BigEndian(os2.AsSpan(62));
        return (BinaryPrimitives.ReadInt16BigEndian(os2.AsSpan(68)) / (double)UnitsPerEm, -BinaryPrimitives.ReadInt16BigEndian(os2.AsSpan(70)) / (double)UnitsPerEm,
            BinaryPrimitives.ReadInt16BigEndian(os2.AsSpan(72)) / (double)UnitsPerEm, (selection & 0x80) != 0);
    }

    /// <summary>The outline of a glyph as SVG path data in font units, y down; "" for glyphs without contours.</summary>
    public string Outline(uint glyph) => outlines.GetOrAdd(glyph, g => GlyphOutlines.Draw(font, g));

    /// <summary>The outline of a glyph as Office imitates a bold or an italic face this font does not have (see GlyphOutlines.Draw).</summary>
    public string Outline(uint glyph, bool bold, bool italic) =>
        bold || italic ? imitated.GetOrAdd((glyph, bold, italic), g => GlyphOutlines.Draw(font, g.Glyph, g.Bold, g.Italic, UnitsPerEm)) : Outline(glyph);

    /// <summary>The bottom and top of a glyph's ink in font units (y up); zero for empty glyphs.</summary>
    public (double Bottom, double Top) GlyphBounds(uint glyph) =>
        font.TryGetGlyphExtents(glyph, out var extents) ? (extents.YBearing + extents.Height, extents.YBearing) : (0, 0);

    /// <summary>The left and right of a glyph's ink from its origin in font units; zero for empty glyphs.</summary>
    public (double Left, double Right) GlyphSpan(uint glyph) =>
        font.TryGetGlyphExtents(glyph, out var extents) ? (extents.XBearing, extents.XBearing + extents.Width) : (0, 0);

    /// <summary>Whether the font has a glyph for every character of <paramref name="text"/> (controls and spaces aside).</summary>
    public bool Covers(string text)
    {
        foreach (var rune in text.EnumerateRunes())
        {
            if (rune.Value < 0x21 || System.Text.Rune.IsWhiteSpace(rune) || System.Text.Rune.IsControl(rune) || rune.Value is 0x200E or 0x200F)
                continue;
            if (!font.TryGetGlyph((uint)rune.Value, out var glyph) || glyph == 0 || Blank(rune.Value, glyph))
                return false;
        }
        return true;
    }

    /// <summary>
    /// Horizontal format 0 pairs of a version 0 'kern' table. Subtable lengths are not trusted (large tables
    /// overflow the 16-bit field); the pair count gives the size.
    /// </summary>
    static Dictionary<uint, short>? ReadKerning(byte[] data, int offset)
    {
        if (offset + 4 > data.Length || BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(offset)) != 0)
            return null;
        var pairs = new Dictionary<uint, short>();
        var count = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(offset + 2));
        var position = offset + 4;
        for (var t = 0; t < count && position + 14 <= data.Length; t++)
        {
            var coverage = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(position + 4));
            var nPairs = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(position + 6));
            var horizontal = (coverage & 0x07) == 0x01 && coverage >> 8 == 0;
            var overrides = (coverage & 0x08) != 0;
            for (var i = 0; i < nPairs && horizontal; i++)
            {
                var record = position + 14 + i * 6;
                if (record + 6 > data.Length)
                    break;
                var key = (uint)BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(record)) << 16 | BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(record + 2));
                var value = BinaryPrimitives.ReadInt16BigEndian(data.AsSpan(record + 4));
                pairs[key] = overrides || !pairs.TryGetValue(key, out var existing) ? value : (short)(existing + value);
            }
            position += 14 + nPairs * 6;
        }
        return pairs.Count > 0 ? pairs : null;
    }

    Dictionary<ushort, char>? glyphToChar;

    /// <summary>A reverse character map (glyph id to the first BMP character using it), for glyph-index text in metafiles.</summary>
    public IReadOnlyDictionary<ushort, char> GlyphToChar()
    {
        if (glyphToChar != null)
            return glyphToChar;
        var map = new Dictionary<ushort, char>();
        for (var c = 0x20; c <= 0xFFFF; c++)
        {
            if (c is >= 0xD800 and <= 0xDFFF) continue;
            if (font.TryGetGlyph((uint)c, out var glyph) && glyph != 0 && glyph <= ushort.MaxValue)
                map.TryAdd((ushort)glyph, (char)c);
        }
        return glyphToChar = map;
    }

    static Feature[] Parse(params string[] features) =>
        features.Select(f => Feature.TryParse(f, out var feature) ? feature : throw new InvalidOperationException(f)).ToArray();

    public void Dispose()
    {
        font.Dispose();
        face.Dispose();
        blob.Dispose();
    }
}
