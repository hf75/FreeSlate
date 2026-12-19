using FreeSlate.Rendering;
using SkiaSharp;

namespace FreeSlate.Skia;

/// <summary>Device-pixel sampling for a page returned by PdfDocument.ReadPage.
/// This option uses the scan converter shared by process and named plates.</summary>
public static class PdfDeviceRaster
{
    /// <summary>Render the page in RGB against white. Fill intersected device
    /// pixels and sample images at pixel centres. Glyphs keep their own
    /// rendering rules. The source scene and the zoom setting are unchanged.</summary>
    public static byte[] DevicePng(this PdfPageResult page, int dpi, SkiaStatistics? statistics = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(page);
        cancellationToken.ThrowIfCancellationRequested();
        if (dpi is < 1 or > 9600) throw new ArgumentOutOfRangeException(nameof(dpi));
        if (page.Scene.Items.Count != 1 || page.Scene.Items[0] is not VectorCanvas surface)
            throw new ArgumentException("Expected a PDF page scene.", nameof(page));
        double w = Math.Ceiling(surface.Width*dpi/72), h = Math.Ceiling(surface.Height*dpi/72);
        if (!(w is >= 1 and <= 65_536 && h is >= 1 and <= 65_536 && w*h <= 40_000_000))
            throw new InvalidDataException("Device raster limit.");
        int width = (int)w, height = (int)h;
        statistics ??= new();
        var missing = statistics.Pictures;
        using var bitmap = new SKBitmap(width, height, SKColorType.Rgba8888, SKAlphaType.Premul);
        if (bitmap.IsNull) throw new InvalidDataException("Cannot allocate the device raster.");
        using var canvas = new SKCanvas(bitmap);
        canvas.Clear(SKColors.White);
        canvas.Scale(dpi/96f);
        VectorDrawing.Draw(canvas, surface, statistics, null, true,
            scanner: new PdfScanConverter(width,height,cancellationToken));
        canvas.Flush();
        cancellationToken.ThrowIfCancellationRequested();
        if (statistics.Pictures != missing) throw new InvalidDataException("Incomplete image coverage in device rendering.");
        using var data = bitmap.Encode(SKEncodedImageFormat.Png, 100);
        return data?.ToArray() ?? throw new InvalidDataException("Cannot encode the device raster.");
    }
}
