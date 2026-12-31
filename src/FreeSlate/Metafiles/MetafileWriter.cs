using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Fonts;
using FreeSlate.Html;
using FreeSlate.Pdf;
using FreeSlate.Rendering;
using FreeSlate.Text;
using Point = (double X, double Y);

namespace FreeSlate.Metafiles;

/// <summary>
/// Writes what is drawn, a scene's items, as an enhanced metafile ([MS-EMF]): the form in which Office keeps the picture of
/// an object it does not draw itself (a picture of cells, an embedded file's icon). Areas, lines and texts stay what they
/// are, so that the picture is as sharp at any size; letters that are turned, mirrored or stretched are drawn by their
/// outlines. What a metafile has no plain records for is drawn as near as they come: a gradient or a pattern as an area in
/// the middle of its colors, no shadows, pictures as bitmaps of what is seen of them.
/// </summary>
public sealed class MetafileWriter
{
    /// <summary>The metafile's units to a pixel: places are kept to a sixteenth of a pixel, as Excel keeps them.</summary>
    const int Fine = 16;

    /// <summary>The pixels at 96 to the inch in a point.</summary>
    const double Css = 96 / 72.0;

    /// <summary>The device a metafile is drawn for, in pixels and millimeters: 96 pixels to the inch.</summary>
    static readonly (int Width, int Height, int Wide, int High) Device = (1920, 960, 508, 254);

    readonly MemoryStream bytes = new();
    readonly BinaryWriter output;
    int records;

    /// <summary>The pens, brushes and fonts made so far, by what they are, and those that are used now.</summary>
    readonly Dictionary<string, int> objects = new(StringComparer.Ordinal);
    (int Pen, int Brush, int Font, int Color) used;

    MetafileWriter() => output = new BinaryWriter(bytes, Encoding.Unicode);

    /// <summary>The items as a metafile of a size in points.</summary>
    /// <param name="word">Whether it is for a Word document. Word shows a pixel more than the frame says (see <see cref="EmfPlayer"/>).</param>
    public static byte[] Write(IEnumerable<SceneItem> items, double width, double height, bool word = false)
    {
        var (wide, high) = (Math.Max(1, (int)Math.Round(width * Css)), Math.Max(1, (int)Math.Round(height * Css)));
        var writer = new MetafileWriter();
        writer.output.Write(new byte[108]);
        writer.records++;
        writer.Record(17, 8);                      // SETMAPMODE: units of its own
        writer.Record(10, 0, 0);                   // SETWINDOWORGEX
        writer.Record(9, wide * Fine, high * Fine);   // SETWINDOWEXTEX
        writer.Record(12, 0, 0);                   // SETVIEWPORTORGEX
        writer.Record(11, wide, high);             // SETVIEWPORTEXTEX
        writer.Record(18, 1);                      // SETBKMODE: nothing behind letters
        writer.Record(19, 2);                      // SETPOLYFILLMODE: by the direction of the figures, as SVG
        writer.Record(22, 24);                     // SETTEXTALIGN: from the left, on the baseline
        writer.Draw(items, Matrix.Identity);
        writer.Record(14, 0, 16, 20);              // EOF
        return word ? writer.Finished(wide, high, Math.Max(1, width * Css - 1), Math.Max(1, height * Css - 1)) : writer.Finished(wide, high, wide, high);
    }

    byte[] Finished(int wide, int high, double right, double bottom)
    {
        output.Flush();
        var size = (int)bytes.Length;
        bytes.Position = 0;
        foreach (var value in (int[])[1, 108, 0, 0, wide - 1, high - 1, 0, 0, Hundredths(right), Hundredths(bottom), 0x464D4520, 0x10000, size, records, objects.Count + 1, 0, 0, 0,
            Device.Width, Device.Height, Device.Wide, Device.High, 0, 0, 0, Device.Wide * 1000, Device.High * 1000])
            output.Write(value);
        output.Flush();
        return bytes.ToArray();

        static int Hundredths(double pixels) => (int)Math.Round(pixels * 2540 / 96.0);
    }

    // ---------------------------------------------------------------- records

    void Record(int type, params ReadOnlySpan<int> values)
    {
        output.Write(type);
        output.Write(8 + 4 * values.Length);
        foreach (var value in values)
            output.Write(value);
        records++;
    }

    static int Unit(double pixels) => (int)Math.Clamp(Math.Round(pixels * Fine), -(1 << 26), 1 << 26);

    static int Color(RgbColor color)
    {
        static int Part(double value) => (int)Math.Round(Math.Clamp(value, 0, 1) * 255);
        return Part(color.R) | Part(color.G) << 8 | Part(color.B) << 16;
    }

    /// <summary>The number of an object, which is made where there is none like it yet.</summary>
    int Object(string what, Action<int> make)
    {
        if (!objects.TryGetValue(what, out var number))
        {
            objects[what] = number = objects.Count + 1;
            make(number);
        }
        return number;
    }

    void Use(ref int held, int number)
    {
        if (held == number)
            return;
        held = number;
        Record(37, number);   // SELECTOBJECT
    }

    void Brush(RgbColor color)
    {
        var value = Color(color);
        Use(ref used.Brush, Object($"brush {value}", n => Record(39, n, 0, value, 0)));   // CREATEBRUSHINDIRECT
    }

    /// <summary>A pen so many units wide: cut or round at its ends, sharp, round or cut at corners, with dashes in units.</summary>
    void Pen(int width, RgbColor color, string cap = "flat", string join = "miter", int[]? dashes = null)
    {
        var (value, style) = (Color(color), 0x10000 | (cap switch { "rnd" => 0, "sq" => 0x100, _ => 0x200 }) | (join switch { "round" => 0, "bevel" => 0x1000, _ => 0x2000 }) | (dashes != null ? 7 : 0));
        Use(ref used.Pen, Object($"pen {width} {value} {style} {string.Join(' ', dashes ?? [])}", n =>
            Record(95, [n, 0, 0, 0, 0, style, Math.Max(1, width), 0, value, 0, dashes?.Length ?? 0, .. dashes ?? [0]])));   // EXTCREATEPEN
    }

    void NoPen() => Use(ref used.Pen, unchecked((int)0x80000008));

    // ---------------------------------------------------------------- outlines

    static List<PathData.Piece> Box(double x, double y, double width, double height, Matrix at)
    {
        Point Map(double px, double py) => (at.A * px + at.C * py + at.E, at.B * px + at.D * py + at.F);
        return [new('M', Map(x, y)), new('L', Map(x + width, y)), new('L', Map(x + width, y + height)), new('L', Map(x, y + height)), new('Z', default)];
    }

    static (int Left, int Top, int Right, int Bottom) Bounds(List<PathData.Piece> path)
    {
        var (left, top, right, bottom) = (int.MaxValue, int.MaxValue, int.MinValue, int.MinValue);
        void Count(Point p) => (left, top, right, bottom) = (Math.Min(left, Unit(p.X)), Math.Min(top, Unit(p.Y)), Math.Max(right, Unit(p.X)), Math.Max(bottom, Unit(p.Y)));
        foreach (var piece in path)
        {
            if (piece.Kind == 'Z')
                continue;
            Count(piece.First);
            if (piece.Kind == 'C')
            {
                Count(piece.Second);
                Count(piece.End);
            }
        }
        return left > right ? default : (left, top, right, bottom);
    }

    /// <summary>Makes an outline the device's path; false for one without any figure.</summary>
    bool Path(List<PathData.Piece> path)
    {
        if (path.Count == 0 || path[0].Kind != 'M')
            return false;
        Record(59);   // BEGINPATH
        for (var i = 0; i < path.Count;)
        {
            var kind = path[i].Kind;
            if (kind is 'M' or 'Z')
            {
                if (kind == 'M')
                    Record(27, Unit(path[i].First.X), Unit(path[i].First.Y));   // MOVETOEX
                else
                    Record(61);   // CLOSEFIGURE
                i++;
                continue;
            }
            var from = i;
            while (i < path.Count && path[i].Kind == kind)
                i++;
            var run = path[from..i];
            var points = kind == 'L' ? run.Select(p => p.First).ToList() : run.SelectMany(p => new[] { p.First, p.Second, p.End }).ToList();
            var (left, top, right, bottom) = Bounds(run);
            Record(kind == 'L' ? 6 : 5, [left, top, right, bottom, points.Count, .. points.SelectMany(p => new[] { Unit(p.X), Unit(p.Y) })]);   // POLYLINETO, POLYBEZIERTO
        }
        Record(60);   // ENDPATH
        return true;
    }

    void Area(List<PathData.Piece> path, RgbColor color)
    {
        if (color.A < 0.996)
        {
            if (color.A > 0.002)
                Clipped(path, () => Bitmap(Bounds(path), 1, 1, [Byte(color.R), Byte(color.G), Byte(color.B), Byte(color.A)]));
            return;
        }
        Brush(color);
        var (left, top, right, bottom) = Bounds(path);
        // A plain box is one record.
        if (path.Count == 5 && path.TrueForAll(p => p.Kind != 'C') && path[4].Kind == 'Z')
        {
            NoPen();
            Record(3, [left, top, right, bottom, 4, .. path.Take(4).SelectMany(p => new[] { Unit(p.First.X), Unit(p.First.Y) })]);   // POLYGON
            return;
        }
        if (Path(path))
            Record(62, left, top, right, bottom);   // FILLPATH
    }

    static byte Byte(double part) => (byte)Math.Round(Math.Clamp(part, 0, 1) * 255);

    /// <summary>Draws an outline with a pen so many pixels wide; one that is seen through takes the color it has on white.</summary>
    void Line(List<PathData.Piece> path, double width, RgbColor color, string cap = "flat", string join = "miter", double[]? dashes = null)
    {
        if (color.A < 0.996)
            color = RgbColor.Mix(RgbColor.White, color.WithAlpha(1), color.A);
        var units = Math.Max(1, Unit(width));
        Pen(units, color, cap, join, dashes is { Length: > 0 and <= 16 } ? Array.ConvertAll(dashes, d => Math.Max(1, (int)Math.Round(d * units))) : null);
        var (left, top, right, bottom) = Bounds(path);
        if (Path(path))
            Record(64, left, top, right, bottom);   // STROKEPATH
    }

    void Clipped(List<PathData.Piece> path, Action draw)
    {
        var had = used;
        Record(33);   // SAVEDC
        var level = path.Count == 5 && path[4].Kind == 'Z' && path[0].First.Y == path[1].First.Y && path[1].First.X == path[2].First.X;
        if (level)
        {
            var (left, top, right, bottom) = Bounds(path);
            Record(30, left, top, right, bottom);   // INTERSECTCLIPRECT
        }
        else if (Path(path))
            Record(67, 1);   // SELECTCLIPPATH: what lies in both
        draw();
        Record(34, -1);   // RESTOREDC
        used = had;
    }

    // ---------------------------------------------------------------- bitmaps

    /// <summary>Draws pixels (red, green, blue, alpha, row by row from the top) into a box in the metafile's units.</summary>
    void Bitmap((int Left, int Top, int Right, int Bottom) box, int width, int height, byte[] rgba)
    {
        var (wide, high) = (box.Right - box.Left, box.Bottom - box.Top);
        if (wide <= 0 || high <= 0)
            return;
        output.Write(114);   // ALPHABLEND
        output.Write(108 + 40 + width * height * 4);
        foreach (var value in (int[])[box.Left, box.Top, box.Right, box.Bottom, box.Left, box.Top, wide, high, 0x01FF0000, 0, 0])
            output.Write(value);
        foreach (var value in (float[])[1, 0, 0, 1, 0, 0])
            output.Write(value);
        foreach (var value in (int[])[0xFFFFFF, 0, 108, 40, 148, width * height * 4, width, height])
            output.Write(value);
        foreach (var value in (int[])[40, width, height, 32 << 16 | 1, 0, width * height * 4, 0, 0, 0, 0])
            output.Write(value);
        // The rows from the bottom, the colors as much as the pixel covers.
        for (var y = height - 1; y >= 0; y--)
        {
            for (var x = 0; x < width; x++)
            {
                var i = (y * width + x) * 4;
                var alpha = rgba[i + 3];
                foreach (var part in (int[])[2, 1, 0])
                    output.Write((byte)((rgba[i + part] * alpha + 127) / 255));
                output.Write(alpha);
            }
        }
        records++;
    }

    /// <summary>Draws a picture into a box that stands level, those kinds this library decodes itself, with no more pixels than are seen of it.</summary>
    void Picture(string source, double x, double y, double width, double height, Matrix at)
    {
        if (Math.Abs(at.B) + Math.Abs(at.C) > 1e-6 || at.A <= 0 || at.D <= 0 || Decoded(source) is not var (wide, high, rgba))
            return;
        var box = (Left: Unit(at.A * x + at.E), Top: Unit(at.D * y + at.F), Right: Unit(at.A * (x + width) + at.E), Bottom: Unit(at.D * (y + height) + at.F));
        var (most, highest) = (Math.Max(1, (box.Right - box.Left) * 2 / Fine), Math.Max(1, (box.Bottom - box.Top) * 2 / Fine));
        if (wide > most || high > highest)
            (wide, high, rgba) = Smaller(wide, high, rgba, Math.Min(wide, most), Math.Min(high, highest));
        Bitmap(box, wide, high, rgba);
    }

    static (int, int, byte[]) Smaller(int width, int height, byte[] rgba, int wide, int high)
    {
        var made = new byte[wide * high * 4];
        for (var y = 0; y < high; y++)
        {
            var (top, bottom) = ((int)((long)y * height / high), Math.Max((int)((long)(y + 1) * height / high), (int)((long)y * height / high) + 1));
            for (var x = 0; x < wide; x++)
            {
                var (left, right) = ((int)((long)x * width / wide), Math.Max((int)((long)(x + 1) * width / wide), (int)((long)x * width / wide) + 1));
                var (r, g, b, a) = (0L, 0L, 0L, 0L);
                for (var v = top; v < bottom; v++)
                {
                    for (var u = left; u < right; u++)
                    {
                        var i = (v * width + u) * 4;
                        int alpha = rgba[i + 3];
                        (r, g, b, a) = (r + rgba[i] * alpha, g + rgba[i + 1] * alpha, b + rgba[i + 2] * alpha, a + alpha);
                    }
                }
                var at = (y * wide + x) * 4;
                if (a > 0)
                    (made[at], made[at + 1], made[at + 2]) = ((byte)(r / a), (byte)(g / a), (byte)(b / a));
                made[at + 3] = (byte)(a / ((bottom - top) * (right - left)));
            }
        }
        return (wide, high, made);
    }

    /// <summary>A PNG picture of eight bits a color or a JPEG as pixels; null for others.</summary>
    static (int Width, int Height, byte[] Rgba)? Decoded(string source)
    {
        if (Pictures.Get(source) is not var (_, data))
            return null;
        var (width, height, _, _) = ImageInfo.Read(data);
        if (width <= 0 || height <= 0 || (long)width * height > 40_000_000)
            return null;
        try
        {
            int parts;
            byte[] pixels;
            if (data[0] == 0x89)
                pixels = U3dReader.ReadPng(data, width, height, out parts);
            else if (data[0] == 0xFF)
                pixels = Dct.Decode(data, width, height, -1, out parts, out _);
            else
                return null;
            if (parts is < 1 or > 4 || pixels.Length != width * height * parts)
                return null;
            var rgba = new byte[width * height * 4];
            for (var i = 0; i < width * height; i++)
            {
                var at = i * parts;
                (rgba[4 * i], rgba[4 * i + 1], rgba[4 * i + 2]) = parts >= 3 ? (pixels[at], pixels[at + 1], pixels[at + 2]) : (pixels[at], pixels[at], pixels[at]);
                rgba[4 * i + 3] = parts is 2 or 4 ? pixels[at + parts - 1] : (byte)255;
            }
            return (width, height, rgba);
        }
        catch (Exception e) when (e is NotSupportedException or InvalidDataException or IOException or IndexOutOfRangeException or ArgumentException or OverflowException)
        {
            return null;
        }
    }

    // ---------------------------------------------------------------- texts

    /// <summary>
    /// A text on its baseline at a place in pixels, each character where it stands (as far from the place as Positions
    /// say): as text in the font it is meant for where it stands upright, else by the outlines of its letters.
    /// </summary>
    void Letters(string text, double x, double y, double[] positions, FontData font, double size, RgbColor color, bool bold, bool italic, Matrix at, Func<ShapedGlyph[]> shaped, bool rightToLeft = false)
    {
        if (text.Length == 0 || size <= 0)
            return;
        var upright = Math.Abs(at.B) + Math.Abs(at.C) < 1e-6 && at.A > 0 && Math.Abs(at.A - at.D) < 1e-3 * at.A;
        if (upright && !rightToLeft && positions.Length >= text.Length && text.Length < 1 << 12)
        {
            Use(ref used.Font, Font(MetricTwins.OriginalOf(font.Family) ?? font.Family, Math.Max(1, Unit(size * at.A)), bold, italic));
            if (Color(color) is var value && used.Color != value + 1)
            {
                used.Color = value + 1;
                Record(24, value);   // SETTEXTCOLOR
            }
            var (left, top) = (Unit(at.A * x + at.E), Unit(at.D * y + at.F));
            int Place(int i) => Unit(at.A * (x + (i < positions.Length ? positions[i] : positions[^1])) + at.E);
            var letters = text.Length + 1 & ~1;
            output.Write(84);   // EXTTEXTOUTW
            output.Write(76 + 2 * letters + 4 * text.Length);
            foreach (var bound in (int[])[left, top - Unit(size * at.A), Place(text.Length), top, 2, 0, 0, left, top, text.Length, 76, 0, 0, 0, -1, -1, 76 + 2 * letters])
                output.Write(bound);
            foreach (var letter in text)
                output.Write((ushort)letter);
            if (letters > text.Length)
                output.Write((ushort)0);
            for (var i = 0; i < text.Length; i++)
                output.Write(Place(i + 1) - Place(i));
            records++;
            return;
        }
        var glyphs = shaped();
        var path = new List<PathData.Piece>();
        var scale = size / font.UnitsPerEm;
        var (cluster, place, along) = (-1, 0.0, 0.0);
        if (rightToLeft)
            place = (positions.Length > text.Length ? positions[text.Length] : 0) - glyphs.Sum(g => g.Advance * size);
        foreach (var glyph in glyphs)
        {
            if (!rightToLeft && glyph.Cluster != cluster)
                (cluster, place, along) = (glyph.Cluster, positions[Math.Min(glyph.Cluster, positions.Length - 1)], 0);
            path.AddRange(Outline(font, glyph.Id, at.Then(new Matrix(scale, 0, 0, scale, x + place + along + glyph.OffsetX * size, y - glyph.OffsetY * size))));
            along += glyph.Advance * size;
        }
        if (path.Count > 0)
            Area(path, color);
    }

    static List<PathData.Piece> Outline(FontData font, uint glyph, Matrix at) => font.Outline(glyph) is { Length: > 0 } data ? PathData.Read(data, at) : [];

    int Font(string family, int height, bool bold, bool italic) => Object($"font {family} {height} {bold} {italic}", n =>
    {
        output.Write(82);   // EXTCREATEFONTINDIRECTW
        output.Write(332);
        foreach (var value in (int[])[n, -height, 0, 0, 0, bold ? 700 : 400])
            output.Write(value);
        output.Write((byte)(italic ? 1 : 0));
        // Neither underlined nor struck out, any character set, the precision and quality the device has.
        output.Write([0, 0, 1, 0, 0, 0, 0]);
        var name = family.Length > 31 ? family[..31] : family;
        foreach (var letter in name.PadRight(32, '\0'))
            output.Write((ushort)letter);
        // Its full name, style, script, and what tells fonts apart on devices of long ago: left empty.
        output.Write(new byte[332 - 12 - 92]);
        records++;
    });

    // ---------------------------------------------------------------- the scene

    static RgbColor? Middle(Fill fill) => fill switch
    {
        GradientFill { Stops.Count: > 0 } gradient => new RgbColor(gradient.Stops.Average(s => s.Color.R), gradient.Stops.Average(s => s.Color.G), gradient.Stops.Average(s => s.Color.B), gradient.Stops.Average(s => s.Color.A)),
        PatternFill pattern => RgbColor.Mix(pattern.Background, pattern.Foreground, 0.5),
        _ => Fill.MainColor(fill),
    };

    void Shape(List<PathData.Piece> path, Fill fill, Outline? outline, Matrix at)
    {
        if (fill is PictureFill { Tiling: null } picture && path.Count > 0)
        {
            var (left, top, right, bottom) = Bounds(path);
            var (x, y, width, height) = (left / (double)Fine, top / (double)Fine, (right - left) / (double)Fine, (bottom - top) / (double)Fine);
            var (cut, into) = (picture.SourceRect, picture.FillRect);
            (x, y, width, height) = (x + into.L * width, y + into.T * height, width * (1 - into.L - into.R), height * (1 - into.T - into.B));
            var (across, down) = (width / Math.Max(1e-3, 1 - cut.L - cut.R), height / Math.Max(1e-3, 1 - cut.T - cut.B));
            if (Math.Abs(at.B) + Math.Abs(at.C) < 1e-6 && at.A > 0 && at.D > 0)
                Clipped(path, () => Picture(picture.Image, x - cut.L * across, y - cut.T * down, across, down, Matrix.Identity));
        }
        else if (Middle(fill) is { } color)
            Area(path, color);
        if (outline is { Visible: true } && Middle(outline.Fill) is { } line)
            Line(path, Units.ToPx(outline.WidthEmu) * Math.Sqrt(Math.Abs(at.A * at.D - at.B * at.C)), line, outline.Cap, outline.Join, Dashes.Pattern(outline));
    }

    void Draw(IEnumerable<SceneItem> items, Matrix at)
    {
        // Points are pixels in this one.
        var points = at.Then(Matrix.Scale(Css, Css));
        var scale = Math.Sqrt(Math.Abs(points.A * points.D - points.B * points.C));
        List<PathData.Piece> Way(params ReadOnlySpan<Point> places)
        {
            var way = new List<PathData.Piece>();
            foreach (var (x, y) in places)
                way.Add(new PathData.Piece(way.Count == 0 ? 'M' : 'L', (points.A * x + points.C * y + points.E, points.B * x + points.D * y + points.F)));
            return way;
        }
        foreach (var item in items)
        {
            switch (item)
            {
                case RectItem rect:
                    Area(Box(rect.X, rect.Y, rect.Width, rect.Height, points), rect.Color);
                    break;
                case RuleItem rule:
                    Area(Box(rule.X, rule.Y, rule.Width, rule.Height, points), RgbColor.Black);
                    break;
                case LineItem line:
                    Line(Way((line.X1, line.Y1), (line.X2, line.Y2)), line.Width * scale, line.Color);
                    break;
                case DashesItem dashed:
                    Line([.. dashed.Dashes.SelectMany(d => Way((d.X1, d.Y1), (d.X2, d.Y2)))], dashed.Width * scale, dashed.Color);
                    break;
                case CurveItem curve:
                    Line([.. Way(curve.Start), .. curve.Curves.Select(c => new PathData.Piece('C', Way(c.First)[0].First, Way(c.Second)[0].First, Way(c.End)[0].First))], curve.Width * scale, curve.Color);
                    break;
                case PathsItem paths:
                    foreach (var path in paths.Paths)
                    {
                        var outline = PathData.Read(path.Data, points);
                        if (path.Fill is { } fill)
                        {
                            if (path.EvenOdd)
                                Record(19, 1);   // SETPOLYFILLMODE: every second figure is a hole
                            Area(outline, fill.WithAlpha(fill.A * path.Opacity));
                            if (path.EvenOdd)
                                Record(19, 2);
                        }
                        if (path.Stroke is { } stroke)
                            Line(outline, path.StrokeWidth * scale, stroke.WithAlpha(stroke.A * path.Opacity), path.Round ? "rnd" : "flat", path.Round ? "round" : "miter",
                                path.Dashes.Length == 0 || path.StrokeWidth <= 0 ? null : Array.ConvertAll(path.Dashes, d => d / path.StrokeWidth));
                    }
                    break;
                case ClipItem clip:
                    if (clip.Width > 0 && clip.Height > 0)
                        Clipped(Box(clip.X, clip.Y, clip.Width, clip.Height, points), () => Draw(clip.Items, at));
                    break;
                case BitmapItem bitmap:
                    if (Math.Abs(at.B) + Math.Abs(at.C) < 1e-6 && at.A > 0 && at.D > 0)
                        Bitmap(Bounds(Box(bitmap.X, bitmap.Y, bitmap.Width, bitmap.Height, points)), bitmap.PixelWidth, bitmap.PixelHeight, bitmap.Rgba);
                    break;
                case TextItem text:
                    Letters(text.Text, text.X, text.Y, text.Positions, text.Font, text.Size, text.Color, text.Bold, text.Italic, points.Then(text.Scale == 1 ? Matrix.Identity : Matrix.Translate(text.X, 0).Then(Matrix.Scale(text.Scale, 1)).Then(Matrix.Translate(-text.X, 0))),
                        () => text.Font.GlyphsWithFeatures(text.Text, text.Features, text.RightToLeft, text.Language), text.RightToLeft);
                    break;
                case SvgTextItem { Hidden: false } text:
                    Letters(text.Text, 0, text.Y, text.Positions, text.Font, text.Size, text.Color, text.Bold, text.Italic, at, () => text.Font.Glyphs(text.Text, text.Kerning, text.RightToLeft), text.RightToLeft);
                    break;
                case LabelItem label:
                {
                    var width = label.Font.Width(label.Text, false) * label.Size;
                    Letters(label.Text, label.X - width, label.Y, [0], label.Font, label.Size, label.Color, label.Bold, label.Italic, points, () => label.Font.Glyphs(label.Text, false, false));
                    break;
                }
                case GlyphsItem glyphs:
                {
                    var size = glyphs.Size / glyphs.Font.UnitsPerEm;
                    Area([.. glyphs.Glyphs.SelectMany(g => Outline(glyphs.Font, g.Id, points.Then(new Matrix(size * glyphs.Scale, 0, 0, size, glyphs.X + g.X * size, glyphs.Y + g.Y * size))))], glyphs.Color);
                    break;
                }
                case GlyphRunItem run:
                {
                    List<PathData.Piece> path = [.. run.Glyphs.SelectMany(g => Outline(run.Font, g.Glyph, at.Then(new Matrix(run.Scale, 0, 0, run.Scale * (g.Stretch ?? 1), run.X + g.X * run.Scale, run.Y + g.Y * run.Scale))))];
                    if (path.Count > 0)
                        Shape(path, run.Paint ?? new SolidFill(run.Color), run.Outline, at);
                    break;
                }
                case ShapePathItem shape:
                {
                    var own = shape.Transform is { } transform ? at.Then(transform) : at;
                    Shape(PathData.Read(shape.Data, own), shape.Fill, shape.Outline, own);
                    break;
                }
                case ShapeRectItem rect:
                    Shape(Box(rect.X, rect.Y, rect.Width, rect.Height, at), rect.Fill, rect.Outline, at);
                    break;
                case ShapeEllipseItem ellipse:
                    Shape(PathData.Ellipse(0, 0, ellipse.RadiusX, ellipse.RadiusY, at.Then(Matrix.Translate(ellipse.X, ellipse.Y)).Then(Matrix.Rotate(ellipse.Angle))), ellipse.Fill, null, at);
                    break;
                case ImageItem image:
                    Picture(image.Source, image.X, image.Y, image.Width, image.Height, at);
                    break;
                case PictureItem picture:
                    Clipped(PathData.Read(picture.ClipPath, at), () => Picture(picture.Source, picture.X, picture.Y, picture.Width, picture.Height, at));
                    break;
                case BoxItem box:
                    Draw(box.Items, box.Transform is { } place ? at.Then(place) : at);
                    break;
                case TransformItem transformed:
                    Draw(transformed.Items, at.Then(transformed.Transform));
                    break;
                case SvgGroupItem group:
                    Draw(group.Items, group.Transform is { } moved ? at.Then(moved) : at);
                    break;
                case RotatedItem turned:
                    Draw(turned.Items, at.Then(Matrix.Translate(turned.PivotX * Css, turned.PivotY * Css)).Then(Matrix.Rotate(turned.Angle)).Then(Matrix.Translate(-turned.PivotX * Css, -turned.PivotY * Css)));
                    break;
                case AcrossItem across:
                    Draw(across.Items, at.Then(Matrix.Translate(across.X * Css, across.Y * Css)).Then(Matrix.Rotate(-90)));
                    break;
                case IHoldsItems holder:
                    Draw(holder.Items, at);
                    break;
            }
        }
    }
}
