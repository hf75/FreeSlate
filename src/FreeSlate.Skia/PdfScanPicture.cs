using SkiaSharp;

namespace FreeSlate.Skia;

public static partial class SkiaScene
{
    /// <summary>A page as a picture for something that reads its text, with all that is drawn on it. <see cref="PdfDocument.Scan(int, double)"/>
    /// only has the pictures of a page; this is for pages whose letters are drawings.</summary>
    /// <param name="page">From 1 on.</param>
    /// <param name="resolution">How many pixels an inch has. 0 stands for 300.</param>
    public static PdfScan DrawScan(this PdfDocument source,int page,double resolution = 0)
    {
        ArgumentNullException.ThrowIfNull(source);
        if (resolution == 0) resolution = 300;
        if (!(resolution is >= 1 and <= 2400)) throw new ArgumentOutOfRangeException(nameof(resolution));
        var scene = source.Scene(page);
        // As many pixels as a scan has at most.
        resolution = Math.Min(resolution,Math.Sqrt(40e6/Math.Max(1e-6,scene.Width*scene.Height/72/72)));
        double scale = resolution/96;
        int width = Math.Max(1,(int)Math.Round(scene.Width*resolution/72)), height = Math.Max(1,(int)Math.Round(scene.Height*resolution/72));
        using var bitmap = new SKBitmap(new SKImageInfo(width,height,SKColorType.Rgba8888,SKAlphaType.Premul));
        using (var surface = SKSurface.Create(bitmap.Info,bitmap.GetPixels(),bitmap.RowBytes))
        {
            surface.Canvas.Clear(SKColors.White);
            surface.Canvas.Scale((float)scale);
            Draw(scene,surface.Canvas);
        }
        var pixels = new byte[3*width*height];
        var drawn = bitmap.GetPixelSpan();
        for (int y = 0, to = 0; y < height; y++)
            for (int x = 0, from = y*bitmap.RowBytes; x < width; x++, from += 4, to += 3) (pixels[to],pixels[to+1],pixels[to+2]) = (drawn[from],drawn[from+1],drawn[from+2]);
        return new(width,height,pixels) { Resolution = resolution,Languages = source.CatalogLanguage is { Length:>0 } known ? [known] : [] };
    }
}
