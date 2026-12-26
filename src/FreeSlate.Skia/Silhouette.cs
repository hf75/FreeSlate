using System.Numerics;
using System.Runtime.InteropServices;
using SkiaSharp;

namespace FreeSlate.Skia;

/// <summary>
/// What a drawing covers, in the pixels it is drawn in, grown or shrunk by rectangles as glows and soft edges are made.
/// Skia's own dilation looks at every pixel of the rectangle, so that a glow of 10 pt in a chart took close to a second
/// at 300 dots an inch; here the extremes of a run are made of those of runs half as long, the same pixels in a few
/// milliseconds.
/// </summary>
sealed class Silhouette
{
    /// <summary>A drawing of more pixels a side is left to Skia.</summary>
    const int Largest = 1 << 15;

    readonly byte[] alpha;
    readonly SKSizeI size;
    readonly SKPointI origin;
    readonly SKMatrix pixels;

    Silhouette(byte[] alpha, SKSizeI size, SKPointI origin, SKMatrix pixels)
    {
        this.alpha = alpha;
        this.size = size;
        this.origin = origin;
        this.pixels = pixels;
    }

    /// <summary>
    /// The silhouette of a picture, as far as what lies <paramref name="reach"/> round it shows; null where nothing does,
    /// and where it is not known what pixels it lands on, so that Skia filters it in those it has by then.
    /// </summary>
    /// <param name="onto">The matrix the picture lands on the pixels under that filters work in, or null for one drawn later at any size.</param>
    /// <param name="shown">What shows of the picture's coordinates (a canvas's clip).</param>
    public static Silhouette? Of(SKPicture picture, SKMatrix? onto, SKRect shown, double reach)
    {
        if (onto is not { Persp0: 0, Persp1: 0 } matrix)
            return null;
        // A turned or flipped drawing is filtered as it lies on its own axes, in pixels of the same size, and turned afterwards.
        if (matrix.SkewX != 0 || matrix.SkewY != 0 || matrix.ScaleX < 0 || matrix.ScaleY < 0)
            matrix = SKMatrix.CreateScale(MathF.Sqrt(matrix.ScaleX * matrix.ScaleX + matrix.SkewY * matrix.SkewY), MathF.Sqrt(matrix.ScaleY * matrix.ScaleY + matrix.SkewX * matrix.SkewX));
        var seen = SKRect.Inflate(shown, (float)reach, (float)reach);
        if (!seen.IntersectsWith(picture.CullRect) || !matrix.IsInvertible)
            return null;
        seen.Intersect(picture.CullRect);
        var box = SKRectI.Ceiling(matrix.MapRect(seen), true);
        box.Inflate(1, 1);
        if (box.Width > Largest || box.Height > Largest)
            return null;
        using var surface = SKSurface.Create(new SKImageInfo(box.Width, box.Height, SKColorType.Rgba8888, SKAlphaType.Premul));
        if (surface == null)
            return null;
        surface.Canvas.Translate(-box.Left, -box.Top);
        surface.Canvas.Concat(matrix);
        surface.Canvas.DrawPicture(picture);
        using var drawn = surface.PeekPixels();
        var alpha = new byte[box.Width * box.Height];
        for (var y = 0; y < box.Height; y++)
        {
            var row = MemoryMarshal.Cast<byte, uint>(drawn.GetPixelSpan()[(y * drawn.RowBytes)..])[..box.Width];
            for (var x = 0; x < row.Length; x++)
                alpha[y * box.Width + x] = (byte)(row[x] >> 24);
        }
        return new Silhouette(alpha, new SKSizeI(box.Width, box.Height), new SKPointI(box.Left, box.Top), matrix);
    }

    /// <summary>The silhouette opaque wherever it is not clear.</summary>
    public Silhouette Solid()
    {
        var solid = new byte[alpha.Length];
        for (var k = 0; k < solid.Length; k++)
            solid[k] = alpha[k] > 0 ? (byte)255 : (byte)0;
        return new Silhouette(solid, size, origin, pixels);
    }

    /// <summary>What half a rectangle's side is in whole pixels, as Skia rounds it.</summary>
    (int X, int Y) Pixels(double width, double height) =>
        ((int)Math.Floor(Math.Abs(width * pixels.ScaleX) + 0.5), (int)Math.Floor(Math.Abs(height * pixels.ScaleY) + 0.5));

    /// <summary>The silhouette grown by rectangles of these half sides, all of them together.</summary>
    public SKImageFilter Grown(params ReadOnlySpan<(double X, double Y)> halves)
    {
        var most = (X: 0, Y: 0);
        foreach (var (x, y) in halves)
            most = (Math.Max(most.X, Pixels(x, y).X), Math.Max(most.Y, Pixels(x, y).Y));
        var (width, height) = (size.Width + 2 * most.X, size.Height + 2 * most.Y);
        var made = new byte[width * height];
        var wide = new byte[(width + 2 * most.X) * (height + 2 * most.Y)];
        foreach (var half in halves)
        {
            // Every run begins where it is written to: the drawing lies a whole side further on, so that the first run just reaches it.
            var (rx, ry) = Pixels(half.X, half.Y);
            var (w, h) = (size.Width + 4 * rx, size.Height + 4 * ry);
            var run = wide.AsSpan(0, w * h);
            run.Clear();
            for (var y = 0; y < size.Height; y++)
                alpha.AsSpan(y * size.Width, size.Width).CopyTo(run[((y + 2 * ry) * w + 2 * rx)..]);
            Extremes(run, w, h, 2 * rx + 1, 2 * ry + 1, least: false);
            for (var y = 0; y < size.Height + 2 * ry; y++)
                Extreme(made.AsSpan((y + most.Y - ry) * width + most.X - rx, size.Width + 2 * rx), run.Slice(y * w, size.Width + 2 * rx), least: false);
        }
        // With the drawing itself, which lies within it: Skia finds no bounds of a recorded filter that takes nothing, and
        // leaves it out wherever a clip cuts the recording (a glow at the edge of a slide).
        return SKImageFilter.CreateMerge([Filter(made, width, height, new SKPointI(origin.X - most.X, origin.Y - most.Y)),
            SKImageFilter.CreateColorFilter(SKColorFilter.CreateColorMatrix([0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0]))]);
    }

    /// <summary>The silhouette shrunk by rectangles of these half sides, by all of them; what lies round it is clear.</summary>
    public SKImageFilter Shrunk(params ReadOnlySpan<(double X, double Y)> halves)
    {
        var made = alpha.ToArray();
        var run = new byte[made.Length];
        var one = new byte[made.Length];
        foreach (var half in halves)
        {
            var (rx, ry) = Pixels(half.X, half.Y);
            var (width, height) = (size.Width - 2 * rx, size.Height - 2 * ry);
            if (width <= 0 || height <= 0)
                return Filter(new byte[1], 1, 1, origin);
            alpha.CopyTo(run, 0);
            Extremes(run, size.Width, size.Height, 2 * rx + 1, 2 * ry + 1, least: true);
            Array.Clear(one);
            for (var y = 0; y < height; y++)
                run.AsSpan(y * size.Width, width).CopyTo(one.AsSpan((y + ry) * size.Width + rx));
            Extreme(made, one, least: true);
        }
        return Filter(made, size.Width, size.Height, origin);
    }

    /// <summary>
    /// Each pixel becomes the extreme of the rectangle that begins with it and reaches to the right and down: that of a run
    /// is made of two of runs half as long. Pixels whose rectangle reaches beyond the edges hold no more than what lies within.
    /// </summary>
    static void Extremes(Span<byte> data, int width, int height, int across, int down, bool least)
    {
        for (var length = 1; length < across;)
        {
            var step = Math.Min(length, across - length);
            for (var y = 0; y < height && step < width; y++)
                Extreme(data.Slice(y * width, width - step), data.Slice(y * width + step, width - step), least);
            length += step;
        }
        for (var length = 1; length < down;)
        {
            var step = Math.Min(length, down - length);
            for (var y = 0; y + step < height; y++)
                Extreme(data.Slice(y * width, width), data.Slice((y + step) * width, width), least);
            length += step;
        }
    }

    /// <summary>The larger or the smaller of each two bytes, from the first on, so that <paramref name="other"/> may lie further on in the same row.</summary>
    static void Extreme(Span<byte> into, ReadOnlySpan<byte> other, bool least)
    {
        var x = 0;
        for (; x <= into.Length - Vector<byte>.Count; x += Vector<byte>.Count)
        {
            var (one, two) = (new Vector<byte>(into[x..]), new Vector<byte>(other[x..]));
            (least ? Vector.Min(one, two) : Vector.Max(one, two)).CopyTo(into[x..]);
        }
        for (; x < into.Length; x++)
            into[x] = least ? Math.Min(into[x], other[x]) : Math.Max(into[x], other[x]);
    }

    /// <summary>Black as opaque as these bytes say, where they lie in the drawing's coordinates.</summary>
    SKImageFilter Filter(byte[] made, int width, int height, SKPointI at)
    {
        var black = new uint[made.Length];
        for (var k = 0; k < made.Length; k++)
            black[k] = (uint)made[k] << 24;
        using var image = SKImage.FromPixelCopy(new SKImageInfo(width, height, SKColorType.Rgba8888, SKAlphaType.Premul), MemoryMarshal.AsBytes(black.AsSpan()));
        var place = pixels.Invert().MapRect(SKRect.Create(at.X, at.Y, width, height));
        return SKImageFilter.CreateImage(image, SKRect.Create(width, height), place, new SKSamplingOptions(SKFilterMode.Linear));
    }
}
