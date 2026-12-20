using System.Collections.Concurrent;
using System.Buffers.Binary;
using System.Text;
using FreeSlate.Fonts;

namespace FreeSlate.Xlsx;

/// <summary>
/// The widths of a font's characters on the screen, in whole pixels at 96 pixels per inch: what Excel measures a cell's
/// text with to see whether it fits the column.
/// </summary>
public abstract class FontWidths
{
    int digit = -1;

    /// <summary>The width of a character (a Unicode code point) in pixels.</summary>
    public abstract int Width(int character);

    /// <summary>The width of a text: the sum of its characters' widths.</summary>
    public int Width(ReadOnlySpan<char> text)
    {
        var width = 0;
        foreach (var rune in text.EnumerateRunes())
            width += Width(rune.Value);
        return width;
    }

    /// <summary>
    /// The pixels a text takes beyond the sum of its characters, as the system says it of the font: one where it makes
    /// the bold of a bitmap font by drawing it twice, what the slant leans over where it slants a bitmap font, none
    /// for other fonts.
    /// </summary>
    public virtual int Overhang => 0;

    /// <summary>The font's height above the baseline in pixels, as the system says it of the font (the ascent of its metrics); 0 where it is not known.</summary>
    public virtual int Ascent => 0;

    /// <summary>Whether the font was asked for slanted (italic), be it a face of its own or one the system slants.</summary>
    public virtual bool Slanted => false;

    /// <summary>
    /// What Excel keeps free at the end of a cell beyond the cell's padding: the font's overhang, and for a slanted
    /// font that has none a fifth of its ascent, whatever the angle of the slant is.
    /// </summary>
    public int Lean => Overhang > 0 || !Slanted ? Overhang : Ascent / 5;

    /// <summary>The width of the widest digit: the unit columns are measured in, and the room General gives every character of a number.</summary>
    public int DigitWidth
    {
        get
        {
            if (digit < 0)
            {
                var widest = 0;
                for (var c = '0'; c <= '9'; c++)
                    widest = Math.Max(widest, Width(c));
                digit = Math.Max(widest, 1);
            }
            return digit;
        }
    }
}

/// <summary>
/// Gives the widths of fonts' characters as the screen draws them. What a narrow cell shows depends on them (a number
/// rounded to the digits that fit, # signs for what does not fit at all), and Excel takes them from Windows, which
/// fits each character to the pixel grid. The engine's own measurer reads the fonts' files: it is exact for fonts that
/// carry their widths per size, and rounds the outline's width for the others, which is a pixel off for some
/// characters at some sizes. A program that can ask the system puts its own measurer in <see cref="Default"/> or gives
/// one to a workbook.
/// </summary>
public abstract class TextMeasurer
{
    /// <summary>The widths of a font of a size in points.</summary>
    public abstract FontWidths Font(string family, double size, bool bold, bool italic);

    /// <summary>
    /// The widths of a font the file says more about than its name: the kind of family it is (1 roman, 2 swiss,
    /// 3 modern, a font whose characters are all of one width, 4 script, 5 decorative; 0 where the file does not say).
    /// Where the family is not installed, Windows gives Excel a font of that kind in its place.
    /// </summary>
    public virtual FontWidths Font(string family, int kind, double size, bool bold, bool italic) => Font(family, size, bold, italic);

    /// <summary>The bitmap font Windows has for small sizes: Excel draws every text below 8 points with it.</summary>
    public const string SmallFonts = "Small Fonts";

    /// <summary>
    /// The widths of the font Excel draws a cell's text with in a window zoomed to so many percent: the cell's font in
    /// the size the zoom makes of it, and <see cref="SmallFonts"/> in its place where that is below 8 points (sizes
    /// count in twentieths of a point), whatever the cell's font is.
    /// </summary>
    public FontWidths Shown(string family, double size, bool bold, bool italic, double zoom = 100, int kind = 0)
    {
        var shown = size * zoom / 100;
        return Math.Round(shown * 20, MidpointRounding.AwayFromZero) < 160 ? Font(SmallFonts, shown, bold, italic) : Font(family, kind, shown, bold, italic);
    }

    /// <summary>The measurer workbooks use unless they are given their own.</summary>
    public static TextMeasurer Default { get; set; } = new FontFileMeasurer(FontLocator.Default);

    /// <summary>The font's height in pixels as Excel asks Windows for it: the size in points at 96 pixels per inch, rounded.</summary>
    public static int PixelsPerEm(double size) => Math.Max(1, (int)Math.Round(size * 96 / 72, MidpointRounding.AwayFromZero));
}

/// <summary>Measures with the fonts' files: the widths a font lists for a size (hdmx) where it has them, else the outline's width rounded to pixels.</summary>
sealed class FontFileMeasurer(FontLocator fonts) : TextMeasurer
{
    readonly ConcurrentDictionary<(string Family, int Size, bool Bold, bool Italic), FontWidths> known = new();
    readonly ConcurrentDictionary<(string Path, int Index), FontFile?> files = new();

    public override FontWidths Font(string family, double size, bool bold, bool italic) =>
        known.GetOrAdd((family.ToLowerInvariant(), PixelsPerEm(size), bold, italic), key => Load(family, key.Size, bold, italic));

    /// <summary>A font of one width for all characters that is not there is replaced by another such font, as Windows does for Excel.</summary>
    public override FontWidths Font(string family, int kind, double size, bool bold, bool italic) =>
        Font(kind == Modern && !family.Equals(SmallFonts, StringComparison.OrdinalIgnoreCase) && !Has(family) ? "Courier New" : family, size, bold, italic);

    const int Modern = 3;
    const string StandIn = "Arial";

    bool Has(string family) => fonts.Faces(family).Any() || MetricTwins.Of(family).Any(twin => fonts.Faces(twin.Family).Any());

    FontWidths Load(string family, int pixels, bool bold, bool italic)
    {
        // The small bitmap font is no file the engine reads: its widths are a table.
        if (family.Equals(SmallFonts, StringComparison.OrdinalIgnoreCase))
            return new SmallFontWidths(pixels, bold, italic);
        // The family's own face, else that of a font with the same widths, else Arial's: the font Windows gives Excel
        // for a family it does not have.
        var own = new[] { family }.Concat(MetricTwins.Of(family).Select(t => t.Family)).ToList();
        foreach (var candidate in own.Append(StandIn).Concat(MetricTwins.Of(StandIn).Select(t => t.Family)))
        {
            var faces = fonts.Faces(candidate).ToList();
            var face = faces.FirstOrDefault(f => f.Bold == bold && f.Italic == italic)
                       ?? faces.FirstOrDefault(f => f.Bold == bold && !f.Italic)
                       ?? faces.FirstOrDefault(f => !f.Bold && !f.Italic)
                       ?? faces.FirstOrDefault();
            if (face == null)
                continue;
            var file = files.GetOrAdd((face.Path, face.Index), _ => FontFile.Read(face));
            if (file != null)
                return new FileWidths(file, pixels, own.Contains(candidate) ? family : StandIn, face.Bold, face.Italic, widen: bold && !face.Bold, slanted: italic);
        }
        return new ApproximateWidths(pixels, bold, italic);
    }

    /// <summary>The tables of a font file that say how wide its characters are.</summary>
    sealed class FontFile
    {
        byte[] data = [];
        int unitsPerEm = 1000, glyphs, longMetrics, metrics, deviceRecords, deviceRecordSize, deviceCount;
        int map, mapFormat;
        int ascent, heights, heightCount;
        bool symbol;

        public static FontFile? Read(FontFace face)
        {
            try
            {
                var data = face.Embedded?.Value ?? File.ReadAllBytes(face.Path);
                var file = new FontFile { data = data };
                return file.Parse(face.Index) ? file : null;
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException or ArgumentException or IndexOutOfRangeException)
            {
                return null;
            }
        }

        ushort U16(int at) => BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(at));
        uint U32(int at) => BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(at));

        bool Parse(int index)
        {
            var start = 0;
            if (data.Length < 12)
                return false;
            if (U32(0) == 0x74746366)
            {
                // A collection: the font of an index.
                if (index >= U32(8))
                    return false;
                start = (int)U32(12 + 4 * index);
            }
            var version = U32(start);
            if (version != 0x00010000 && version != 0x4F54544F && version != 0x74727565)
                return false;
            int head = 0, hhea = 0, maxp = 0, cmap = 0, hdmx = 0, os2 = 0, vdmx = 0, vdmxLength = 0;
            var tables = U16(start + 4);
            for (var i = 0; i < tables; i++)
            {
                var record = start + 12 + 16 * i;
                var offset = (int)U32(record + 8);
                switch (U32(record))
                {
                    case 0x68656164: head = offset; break;
                    case 0x68686561: hhea = offset; break;
                    case 0x6D617870: maxp = offset; break;
                    case 0x636D6170: cmap = offset; break;
                    case 0x686D7478: metrics = offset; break;
                    case 0x68646D78: hdmx = offset; break;
                    case 0x4F532F32: os2 = offset; break;
                    case 0x56444D58: (vdmx, vdmxLength) = (offset, (int)U32(record + 12)); break;
                }
            }
            if (head == 0 || hhea == 0 || maxp == 0 || cmap == 0 || metrics == 0)
                return false;
            unitsPerEm = Math.Max(1, (int)U16(head + 18));
            glyphs = U16(maxp + 4);
            longMetrics = Math.Max(1, (int)U16(hhea + 34));
            if (hdmx != 0)
            {
                deviceCount = (short)U16(hdmx + 2);
                deviceRecordSize = (int)U32(hdmx + 4);
                deviceRecords = hdmx + 8;
            }
            // The ascent Windows goes by: the one of the OS/2 table, else the one of the horizontal header.
            ascent = os2 != 0 ? U16(os2 + 74) : Math.Max(0, (int)(short)U16(hhea + 4));
            if (vdmx != 0 && vdmxLength >= 6)
                Heights(vdmx, vdmxLength);
            // The character map: Unicode in full, else its first 65536 characters, else a symbol font's own.
            var best = 0;
            var count = U16(cmap + 2);
            for (var i = 0; i < count; i++)
            {
                var record = cmap + 4 + 8 * i;
                var (platform, encoding, offset) = (U16(record), U16(record + 2), cmap + (int)U32(record + 4));
                var format = U16(offset);
                var rank = (platform, encoding, format) switch
                {
                    (3, 10, 12) or (0, 4 or 6, 12) => 4,
                    (3, 1, 4) => 3,
                    (0, _, 4) => 2,
                    (3, 0, 4) => 1,
                    _ => 0,
                };
                if (rank > best)
                    (best, map, mapFormat, symbol) = (rank, offset, format, rank == 1);
            }
            return best > 0;
        }

        /// <summary>
        /// Finds the heights the font lists per size (VDMX) for a screen of square pixels: the group of the first
        /// ratio that is one to one or stands for all.
        /// </summary>
        void Heights(int table, int length)
        {
            var ratios = U16(table + 4);
            if (6 + 6 * ratios > length)
                return;
            for (var i = 0; i < ratios; i++)
            {
                var ratio = table + 6 + 4 * i;
                var (x, first, last) = (data[ratio + 1], data[ratio + 2], data[ratio + 3]);
                if (!(x == 0 && first == 0 && last == 0) && !(x == 1 && first <= 1 && last >= 1))
                    continue;
                var group = table + U16(table + 6 + 4 * ratios + 2 * i);
                if (group + 4 > table + length)
                    return;
                var count = U16(group);
                if (group + 4 + 6 * count > table + length)
                    return;
                (heights, heightCount) = (group + 4, count);
                return;
            }
        }

        /// <summary>
        /// The font's height above the baseline at a size as Windows reports it: the one the font lists for the size,
        /// else its ascent in the size, rounded.
        /// </summary>
        public int Ascent(int pixels)
        {
            for (var i = 0; i < heightCount; i++)
            {
                var entry = heights + 6 * i;
                if (U16(entry) == pixels)
                    return (short)U16(entry + 2);
            }
            return (ascent * pixels + unitsPerEm / 2) / unitsPerEm;
        }

        public int Glyph(int character)
        {
            if (symbol && character < 0x100)
                character += 0xF000;
            if (mapFormat == 12)
            {
                var groups = (int)U32(map + 12);
                var (low, high) = (0, groups - 1);
                while (low <= high)
                {
                    var middle = (low + high) / 2;
                    var group = map + 16 + 12 * middle;
                    if (character < U32(group))
                        high = middle - 1;
                    else if (character > U32(group + 4))
                        low = middle + 1;
                    else
                        return (int)(U32(group + 8) + (uint)character - U32(group));
                }
                return 0;
            }
            if (character > 0xFFFF)
                return 0;
            var segments = U16(map + 6) / 2;
            var (ends, starts) = (map + 14, map + 16 + 2 * segments);
            var (deltas, offsets) = (starts + 2 * segments, starts + 4 * segments);
            var (first, last) = (0, segments - 1);
            while (first <= last)
            {
                var middle = (first + last) / 2;
                if (character > U16(ends + 2 * middle))
                    first = middle + 1;
                else if (character < U16(starts + 2 * middle))
                    last = middle - 1;
                else
                {
                    var rangeOffset = U16(offsets + 2 * middle);
                    if (rangeOffset == 0)
                        return (character + U16(deltas + 2 * middle)) & 0xFFFF;
                    var at = offsets + 2 * middle + rangeOffset + 2 * (character - U16(starts + 2 * middle));
                    if (at + 2 > data.Length)
                        return 0;
                    var glyph = U16(at);
                    return glyph == 0 ? 0 : (glyph + U16(deltas + 2 * middle)) & 0xFFFF;
                }
            }
            return 0;
        }

        /// <summary>A glyph's width in pixels at a size: the one the font lists for the size, else its outline's width rounded.</summary>
        public int Width(int glyph, int pixels)
        {
            if ((uint)glyph >= (uint)glyphs)
                glyph = 0;
            for (var i = 0; i < deviceCount; i++)
            {
                var record = deviceRecords + i * deviceRecordSize;
                if (record + 2 + glyph >= data.Length)
                    break;
                if (data[record] == pixels)
                    return data[record + 2 + glyph];
            }
            var advance = U16(metrics + 4 * Math.Min(glyph, longMetrics - 1));
            return (advance * pixels + unitsPerEm / 2) / unitsPerEm;
        }
    }

    /// <summary>
    /// The widths of a face at a size. The family is the one Windows would show, which may be another than the face's
    /// own where a font of the same widths stands in; bold and italic say what the face itself is.
    /// </summary>
    sealed class FileWidths(FontFile file, int pixels, string family, bool bold, bool italic, bool widen, bool slanted) : FontWidths
    {
        readonly int[] basic = new int[256];
        readonly ConcurrentDictionary<int, int> others = new();
        readonly string? fitted = Fitted.Of(family, bold, italic, pixels);

        public override int Ascent => file.Ascent(pixels);

        public override bool Slanted => slanted;

        public override int Width(int character)
        {
            if ((uint)character < 256)
            {
                var known = basic[character];
                if (known == 0)
                    basic[character] = known = Measure(character) + 1;
                return known - 1;
            }
            return others.GetOrAdd(character, Measure);
        }

        int Measure(int character)
        {
            var width = fitted != null && Fitted.Width(fitted, character) is var listed and >= 0 ? listed : file.Width(file.Glyph(character), pixels);
            // A bold the system makes of a regular face is a pixel wider.
            return width + (widen ? 1 : 0);
        }
    }

    /// <summary>
    /// Widths that Windows fits to the pixel grid by the font's own instructions and that neither a list in the font
    /// nor rounding gives, for the fonts and sizes workbooks start with: Calibri and Aptos Narrow at eleven points,
    /// whose digits are seven pixels wide where the outlines say 7.6, and Verdana at ten. Measured from Windows, for
    /// the characters of Latin-1 and the euro; every other character and size is the outline's width rounded.
    /// </summary>
    static class Fitted
    {
        public static string? Of(string family, bool bold, bool italic, int pixels) => (family.ToLowerInvariant(), pixels) switch
        {
            ("calibri", 15) => (bold, italic) switch
            {
                (false, false) => "0123456789$€£¥x=7 eèéêë=8 UÙÚÛÜ=9 M=12 il=4",
                (false, true) => "0123456789$€£¥xe=7 il=3 U=10 M=13",
                _ => "0123456789$€£¥=7",
            },
            ("calibri", 14) when !bold => ",=4 ¨=6",
            ("aptos narrow", 15) => (bold, italic) switch
            {
                (false, false) => "ijìíîï=4 L=6 $+0123456789<=>ES~¢£¥¬±ÈÉÊË×÷€=7 CaÇàáâãäå=8 GH=9",
                (false, true) => "¢=6 $+0123456789<=>~£¥¬±×÷€=7 æ=12",
                _ => "$+0123456789<=>~¢£¥¬±×÷€=7 DÐ=10",
            },
            ("verdana", 13) => (bold, italic) switch
            {
                (false, false) => "ilìíîï=3 \"r=5 t=6 -kx|¦=7 BFKRcç=8 *+<=>DGHNTUY¬±ÐÑÙÚÛÜÝ÷=9 #=10 mæ=11 Æ=12 %=13",
                (true, false) => "!I[]¡ÌÍÎÏ=6 \"-°=7 Tk|¦=8 FKPRvyÞýÿ=9 CDGNU^ÇÐÑÙÚÛÜ€=10 w©®=12 Wæ=14",
                (false, true) => "ilìíîï=3 t=6 Pkx=7 ABFKRScÀÁÂÃÄÅç=8 #+<=>DGHNTUY^~¬±ÐÑ×ÙÚÛÜÝ÷=9 @W=12 %=13",
                (true, true) => "'=5 !IJ¡ÌÍÎÏ=6 -cç=7 STkx=8 AKPVvyÀÁÂÃÄÅýÿ=9 CNUÇÑÙÚÛÜ=10 w©®=12 æ=14",
            },
            _ => null,
        };

        /// <summary>A character's width in a list of "characters=width" entries; -1 where the list does not have it.</summary>
        public static int Width(string list, int character)
        {
            if (character > 0xFFFF)
                return -1;
            foreach (var entry in list.Split(' '))
            {
                var equals = entry.LastIndexOf('=');
                if (entry.AsSpan(0, equals).Contains((char)character))
                    return int.Parse(entry.AsSpan(equals + 1), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture);
            }
            return -1;
        }
    }

    /// <summary>Widths for a machine without the font and without one like it: those of a plain sans serif, by the size.</summary>
    sealed class ApproximateWidths(int pixels, bool bold, bool slanted) : FontWidths
    {
        public override int Ascent => (int)Math.Round(pixels * 0.93, MidpointRounding.AwayFromZero);

        public override bool Slanted => slanted;

        public override int Width(int character)
        {
            var share = character switch
            {
                >= '0' and <= '9' or '$' or '€' or '+' or '=' or '<' or '>' or '#' => 0.507,
                ' ' => 0.226,
                '.' or ',' or ':' or ';' or '\'' or '!' or '|' => 0.25,
                '-' or '(' or ')' or '[' or ']' => 0.306,
                '/' or '\\' or '"' or '*' => 0.39,
                '%' => 0.72,
                'i' or 'j' or 'l' or 'I' => 0.23,
                'f' or 'r' or 't' => 0.33,
                'm' or 'w' or 'M' or 'W' or '@' => 0.82,
                >= 'A' and <= 'Z' => 0.6,
                >= 'a' and <= 'z' => 0.48,
                >= 0x2E80 => 1.0,
                _ => 0.5,
            };
            // Eleven points, the size of most cells: digits of seven pixels, as Calibri and its successors have them.
            if (pixels == 15 && share == 0.507)
                return 7;
            return Math.Max(1, (int)Math.Round(share * pixels * (bold ? 1.04 : 1), MidpointRounding.AwayFromZero));
        }
    }
}
