using FreeSlate.Rendering;
using SkiaSharp;

namespace FreeSlate.Skia;

/// <summary>Paint on a transparent page at a given resolution. Coordinates for
/// CoverageAt and Bounds are displayed page points, measured from the top left.
/// Coverage is sampled before any other content is painted over the sequence.</summary>
public sealed record PdfMarkedCoverage(int Width, int Height, int Dpi, PdfViewBox? Bounds, byte[] Alpha)
{
    public byte CoverageAt(double x, double y)
    {
        double i = x * Dpi / 72, j = y * Dpi / 72;
        return i >= 0 && i < Width && j >= 0 && j < Height ? Alpha[(int)j * Width + (int)i] : (byte)0;
    }

    /// <summary>propertyIndex is zero-based in the result of MarkedProperties(page).</summary>
    public static PdfMarkedCoverage Measure(PdfDocument document, int page, int propertyIndex,
        int dpi = 144, CancellationToken token = default)
    {
        if (dpi is < 1 or > 9600) throw new ArgumentOutOfRangeException(nameof(dpi));
        token.ThrowIfCancellationRequested();
        var (w, h) = document.Size(page);
        return Raster(w,h,dpi,token,()=>document.MarkedScene(page,propertyIndex,token));
    }

    internal static PdfMarkedCoverage Raster(double w,double h,int dpi,CancellationToken token,Func<PageScene> render)
    {
        int width = checked((int)Math.Ceiling(w * dpi / 72)), height = checked((int)Math.Ceiling(h * dpi / 72));
        if (width is <= 0 or > 65536 || height is <= 0 or > 65536 || (long)width * height > 40_000_000)
            throw new InvalidDataException("Marked coverage size limit.");
        var scene = render();
        var stats = new SkiaStatistics();
        using var bitmap = new SKBitmap(width, height, SKColorType.Rgba8888, SKAlphaType.Premul);
        if (bitmap.IsNull) throw new InvalidDataException("Cannot allocate the marked coverage raster.");
        using var canvas = new SKCanvas(bitmap);
        canvas.Clear(SKColors.Transparent);
        canvas.Scale(dpi / 96f);
        foreach (var item in scene.Items.OfType<VectorCanvas>()) VectorDrawing.Draw(canvas, item, stats, null, true);
        canvas.Flush();
        if (stats.Pictures > 0) throw new InvalidDataException("Missing image coverage.");
        var pixels = bitmap.GetPixelSpan();
        var alpha = new byte[width * height];
        int left = width, top = height, right = 0, bottom = 0;
        for (int y = 0; y < height; y++)
        {
            token.ThrowIfCancellationRequested();
            for (int x = 0; x < width; x++)
            {
                byte a = pixels[y * bitmap.RowBytes + x * 4 + 3];
                if (a == 0) continue;
                alpha[y * width + x] = a;
                left = Math.Min(x, left);
                top = Math.Min(y, top);
                right = Math.Max(x + 1, right);
                bottom = y + 1;
            }
        }
        double unit = 72.0 / dpi;
        PdfViewBox? box = right == 0 ? null : new(left * unit, top * unit,
            Math.Min(right * unit, w) - left * unit, Math.Min(bottom * unit, h) - top * unit);
        return new(width, height, dpi, box, alpha);
    }
}
