using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Metafiles;

namespace FreeSlate.Odf;

/// <summary>
/// Pictures changed pixel by pixel, for what OpenDocument cannot say of a picture: cut to a part, mirrored, laid out in a larger
/// box, recolored. All give null for a picture whose pixels cannot be read (a metafile, a drawing).
/// </summary>
static class OdfPixels
{
    /// <summary>The color a picture has on the whole, on white paper; null for one whose pixels cannot be read.</summary>
    public static string? Mean(byte[] picture) =>
        PicturePixels.Decode(picture) is var (width, height, pixels) && width > 0 && height > 0 ? Mean(pixels, width, 0, 0, width, height) : null;

    /// <summary>The color a part of a picture has on the whole, on white paper.</summary>
    public static string Mean(byte[] pixels, int width, int left, int top, int right, int bottom)
    {
        var (red, green, blue, all) = (0L, 0L, 0L, 0L);
        for (var y = top; y < bottom; y++)
            for (var i = (y * width + left) * 4; i < (y * width + right) * 4; i += 4)
            {
                var opaque = pixels[i + 3];
                (red, green, blue, all) = (red + pixels[i] * opaque + 255 * (255 - opaque), green + pixels[i + 1] * opaque + 255 * (255 - opaque), blue + pixels[i + 2] * opaque + 255 * (255 - opaque), all + 255);
            }
        return string.Concat(new[] { red, green, blue }.Select(c => (c / Math.Max(1, all)).ToString("X2", CultureInfo.InvariantCulture)));
    }

    /// <summary>The part of a picture between shares of its sides, those below zero adding empty room, as a PNG.</summary>
    /// <param name="mirrored">Whether left and right change places.</param>
    /// <param name="effects">The color effects as the primitives of an SVG filter (see <see cref="Html.BlipEffects"/>).</param>
    public static byte[]? Baked(byte[] picture, (double L, double T, double R, double B) cut, bool mirrored, string? effects)
    {
        if (PicturePixels.Decode(picture) is not var (width, height, pixels) || width <= 0 || height <= 0)
            return null;
        if (effects != null)
            pixels = Recolored(pixels, effects);
        if (cut != default || mirrored)
        {
            var (left, top) = ((int)Math.Round(cut.L * width), (int)Math.Round(cut.T * height));
            var (w, h) = (width - (int)Math.Round(cut.R * width) - left, height - (int)Math.Round(cut.B * height) - top);
            // More empty room than picture would only make the file large.
            if (w <= 0 || h <= 0 || (long)w * h > 40_000_000)
                return null;
            var part = new byte[w * h * 4];
            for (var y = 0; y < h; y++)
            {
                if (y + top < 0 || y + top >= height)
                    continue;
                for (var x = 0; x < w; x++)
                {
                    var from = (mirrored ? w - 1 - x : x) + left;
                    if (from >= 0 && from < width)
                        pixels.AsSpan(((y + top) * width + from) * 4, 4).CopyTo(part.AsSpan((y * w + x) * 4));
                }
            }
            (width, height, pixels) = (w, h, part);
        }
        return Png.Encode(width, height, pixels);
    }

    /// <summary>
    /// A picture turned about its middle, as far as it shows in a level box: for programs that turn no picture with the shape it fills. It has
    /// as many dots as the picture itself, but no fewer than show its edges well and no more than Office keeps for what a page shows, 220 an inch.
    /// </summary>
    /// <param name="width">How large the picture is shown, in points.</param>
    /// <param name="turn">How far it is turned, clockwise in degrees.</param>
    /// <param name="box">The box, in points from the middle of the picture. What lies beside the picture there has the color of its edge.</param>
    /// <param name="tiled">Whether the picture is laid side by side instead.</param>
    public static byte[]? Turned(byte[] picture, double width, double height, double turn, (double X, double Y, double W, double H) box, bool tiled = false)
    {
        if (PicturePixels.Decode(picture) is not var (wide, high, pixels) || wide <= 0 || high <= 0 || width <= 0 || height <= 0)
            return null;
        var (sin, cos) = Math.SinCos(turn * Math.PI / 180);
        const double Least = 144 / 72.0, Most = 220 / 72.0;
        var (across, down) = (Math.Clamp(Math.Abs(cos) * wide / width + Math.Abs(sin) * high / height, Least, Most), Math.Clamp(Math.Abs(cos) * high / height + Math.Abs(sin) * wide / width, Least, Most));
        var (w, h) = (Math.Max(1, (int)Math.Round(box.W * across)), Math.Max(1, (int)Math.Round(box.H * down)));
        if ((long)w * h > 40_000_000)
            return null;
        var all = new byte[w * h * 4];
        for (var y = 0; y < h; y++)
        {
            for (var x = 0; x < w; x++)
            {
                var (px, py) = (box.X + (x + 0.5) * box.W / w, box.Y + (y + 0.5) * box.H / h);
                var (u, v) = (((px * cos + py * sin) / width + 0.5) * wide - 0.5, ((py * cos - px * sin) / height + 0.5) * high - 0.5);
                (u, v) = tiled ? ((u % wide + wide) % wide, (v % high + high) % high) : (Math.Clamp(u, 0, wide - 1), Math.Clamp(v, 0, high - 1));
                var (left, top) = (Math.Min((int)u, wide - 1), Math.Min((int)v, high - 1));
                var (right, bottom) = tiled ? ((left + 1) % wide, (top + 1) % high) : (Math.Min(left + 1, wide - 1), Math.Min(top + 1, high - 1));
                var (fx, fy) = (u - left, v - top);
                var at = (y * w + x) * 4;
                double alpha = 0, red = 0, green = 0, blue = 0;
                foreach (var (column, row, share) in (ReadOnlySpan<(int, int, double)>)[(left, top, (1 - fx) * (1 - fy)), (right, top, fx * (1 - fy)), (left, bottom, (1 - fx) * fy), (right, bottom, fx * fy)])
                {
                    var from = (row * wide + column) * 4;
                    var weight = share * pixels[from + 3];
                    (alpha, red, green, blue) = (alpha + weight, red + weight * pixels[from], green + weight * pixels[from + 1], blue + weight * pixels[from + 2]);
                }
                if (alpha <= 0)
                    continue;
                (all[at], all[at + 1], all[at + 2], all[at + 3]) = ((byte)Math.Round(red / alpha), (byte)Math.Round(green / alpha), (byte)Math.Round(blue / alpha), (byte)Math.Round(Math.Min(alpha, 255)));
            }
        }
        return Png.Encode(w, h, all);
    }

    /// <summary>Two or four copies of a picture side by side, each the mirror of its neighbour, as tiles flipped across or down repeat.</summary>
    public static byte[]? Flipped(byte[] picture, bool across, bool down)
    {
        if (PicturePixels.Decode(picture) is not var (width, height, pixels) || width <= 0 || height <= 0)
            return null;
        var (w, h) = (across ? 2 * width : width, down ? 2 * height : height);
        if ((long)w * h > 40_000_000)
            return null;
        var all = new byte[w * h * 4];
        for (var y = 0; y < h; y++)
        {
            for (var x = 0; x < w; x++)
                pixels.AsSpan(((y < height ? y : h - 1 - y) * width + (x < width ? x : w - 1 - x)) * 4, 4).CopyTo(all.AsSpan((y * w + x) * 4));
        }
        return Png.Encode(w, h, all);
    }

    /// <summary>A pattern's tile of 8 × 8 dots in its two colors, a byte a row, the leftmost dot highest.</summary>
    public static byte[] Tile(ReadOnlySpan<byte> bits, Drawing.RgbColor set, Drawing.RgbColor clear)
    {
        var pixels = new byte[8 * 8 * 4];
        for (var i = 0; i < 64; i++)
        {
            var color = (bits[i / 8] & (0x80 >> (i % 8))) != 0 ? set : clear;
            (pixels[4 * i], pixels[4 * i + 1], pixels[4 * i + 2], pixels[4 * i + 3]) = (Byte(color.R), Byte(color.G), Byte(color.B), Byte(color.A));
        }
        return Png.Encode(8, 8, pixels);
    }

    /// <summary>The pattern a small picture of two colors is a tile of, by its name, with its colors "RRGGBB" and their opacity; null for other pictures.</summary>
    public static (string Preset, (string Color, double Opacity) Set, (string Color, double Opacity) Clear)? Pattern(byte[] picture)
    {
        if (picture.Length > 4096 || PicturePixels.Decode(picture) is not (8, 8, { } pixels))
            return null;
        uint At(int i) => BitConverter.ToUInt32(pixels, 4 * i);
        var first = At(0);
        uint? second = null;
        var bits = new byte[8];
        for (var i = 0; i < 64; i++)
        {
            if (At(i) == first)
                continue;
            if (second != null && second != At(i))
                return null;
            second = At(i);
            bits[i / 8] |= (byte)(0x80 >> (i % 8));
        }
        if (second == null)
            return null;
        static (string, double) Color(uint value) => ($"{value & 0xFF:X2}{value >> 8 & 0xFF:X2}{value >> 16 & 0xFF:X2}", (value >> 24) / 255.0);
        foreach (var (preset, tile) in Drawing.PatternPresets.Tiles)
        {
            if (tile.AsSpan().SequenceEqual(bits))
                return (preset, Color(second.Value), Color(first));
            if (Enumerable.Range(0, 8).All(row => (byte)~tile[row] == bits[row]))
                return (preset, Color(first), Color(second.Value));
        }
        return null;
    }

    static byte Byte(double share) => (byte)Math.Clamp((int)Math.Round(share * 255), 0, 255);

    /// <summary>The pixels after the primitives of a filter that changes colors: matrices, transfer functions, floods and how they are put together.</summary>
    static byte[] Recolored(byte[] pixels, string effects)
    {
        var filter = XElement.Parse("<filter>" + effects + "</filter>");
        var results = new Dictionary<string, float[]>(StringComparer.Ordinal);
        var source = new float[pixels.Length];
        for (var i = 0; i < pixels.Length; i++)
            source[i] = pixels[i] / 255f;
        var last = source;
        float[] In(XElement step, string name = "in") => (string?)step.Attribute(name) is { } from && from != "SourceGraphic" ? results.GetValueOrDefault(from) ?? last : step.Attribute(name) != null ? source : last;
        static double[] Numbers(XElement step, string name) =>
            [.. ((string?)step.Attribute(name) ?? "").Split([' ', ','], StringSplitOptions.RemoveEmptyEntries).Select(n => double.Parse(n, CultureInfo.InvariantCulture))];
        foreach (var step in filter.Elements())
        {
            var input = In(step);
            var made = new float[pixels.Length];
            switch (step.Name.LocalName)
            {
                case "feColorMatrix":
                    var m = Matrix((string?)step.Attribute("type"), Numbers(step, "values"));
                    for (var i = 0; i < input.Length; i += 4)
                    {
                        for (var row = 0; row < 4; row++)
                            made[i + row] = (float)Math.Clamp(m[5 * row] * input[i] + m[5 * row + 1] * input[i + 1] + m[5 * row + 2] * input[i + 2] + m[5 * row + 3] * input[i + 3] + m[5 * row + 4], 0, 1);
                    }
                    break;
                case "feComponentTransfer":
                    var tables = new[] { "R", "G", "B", "A" }.Select(channel => Transfer(step.Element("feFunc" + channel))).ToArray();
                    for (var i = 0; i < input.Length; i++)
                        made[i] = tables[i % 4] is { } table ? table[(int)Math.Round(input[i] * 255)] : input[i];
                    break;
                case "feFlood":
                    var color = Drawing.RgbColor.FromHex((string?)step.Attribute("flood-color") ?? "#000000");
                    var opacity = (float)(OdfUnits.Number((string?)step.Attribute("flood-opacity")) ?? 1);
                    for (var i = 0; i < made.Length; i += 4)
                        (made[i], made[i + 1], made[i + 2], made[i + 3]) = ((float)color.R, (float)color.G, (float)color.B, opacity);
                    break;
                case "feComposite":
                    var other = In(step, "in2");
                    var outside = (string?)step.Attribute("operator") == "out";
                    for (var i = 0; i < input.Length; i += 4)
                    {
                        input.AsSpan(i, 3).CopyTo(made.AsSpan(i));
                        made[i + 3] = input[i + 3] * (outside ? 1 - other[i + 3] : other[i + 3]);
                    }
                    break;
                case "feMerge":
                    foreach (var node in step.Elements("feMergeNode"))
                    {
                        var over = In(node);
                        for (var i = 0; i < made.Length; i += 4)
                        {
                            var (a, b) = (over[i + 3], made[i + 3] * (1 - over[i + 3]));
                            for (var k = 0; k < 3 && a + b > 0; k++)
                                made[i + k] = (over[i + k] * a + made[i + k] * b) / (a + b);
                            made[i + 3] = a + b;
                        }
                    }
                    break;
                default:
                    // A blur is no matter of colors.
                    made = input;
                    break;
            }
            last = made;
            if ((string?)step.Attribute("result") is { } name)
                results[name] = made;
        }
        var changed = new byte[pixels.Length];
        for (var i = 0; i < changed.Length; i++)
            changed[i] = Byte(last[i]);
        return changed;
    }

    /// <summary>The twenty numbers of a color matrix by its kind (Filter Effects Module 1, 9.6).</summary>
    static double[] Matrix(string? type, double[] values)
    {
        switch (type)
        {
            case "saturate":
                var s = values.Length > 0 ? values[0] : 1;
                return [0.213 + 0.787 * s, 0.715 - 0.715 * s, 0.072 - 0.072 * s, 0, 0, 0.213 - 0.213 * s, 0.715 + 0.285 * s, 0.072 - 0.072 * s, 0, 0, 0.213 - 0.213 * s, 0.715 - 0.715 * s, 0.072 + 0.928 * s, 0, 0, 0, 0, 0, 1, 0];
            case "hueRotate":
                var (sin, cos) = Math.SinCos((values.Length > 0 ? values[0] : 0) * Math.PI / 180);
                return
                [
                    0.213 + cos * 0.787 - sin * 0.213, 0.715 - cos * 0.715 - sin * 0.715, 0.072 - cos * 0.072 + sin * 0.928, 0, 0,
                    0.213 - cos * 0.213 + sin * 0.143, 0.715 + cos * 0.285 + sin * 0.140, 0.072 - cos * 0.072 - sin * 0.283, 0, 0,
                    0.213 - cos * 0.213 - sin * 0.787, 0.715 - cos * 0.715 + sin * 0.715, 0.072 + cos * 0.928 + sin * 0.072, 0, 0,
                    0, 0, 0, 1, 0,
                ];
            default:
                return values.Length == 20 ? values : [1, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 1, 0];
        }
    }

    /// <summary>What a transfer function makes of the 256 values of a channel; null for one that leaves them.</summary>
    static float[]? Transfer(XElement? function)
    {
        if (function == null)
            return null;
        double Said(string name, double otherwise) => OdfUnits.Number((string?)function.Attribute(name)) ?? otherwise;
        double[] table = [.. ((string?)function.Attribute("tableValues") ?? "").Split([' ', ','], StringSplitOptions.RemoveEmptyEntries).Select(n => double.Parse(n, CultureInfo.InvariantCulture))];
        return [.. Enumerable.Range(0, 256).Select(i =>
        {
            var value = i / 255.0;
            var made = (string?)function.Attribute("type") switch
            {
                "linear" => value * Said("slope", 1) + Said("intercept", 0),
                "discrete" when table.Length > 0 => table[Math.Min(table.Length - 1, (int)(value * table.Length))],
                "table" when table.Length > 1 => (int)Math.Min(table.Length - 2, value * (table.Length - 1)) is var k ? table[k] + (value * (table.Length - 1) - k) * (table[k + 1] - table[k]) : value,
                _ => value,
            };
            return (float)Math.Clamp(made, 0, 1);
        })];
    }
}
