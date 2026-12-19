using FreeSlate.Rendering;
using SkiaSharp;

namespace FreeSlate.Skia;

/// <summary>Local rasterization of a complete retained 3D view, including its
/// PDF overlay and dimensions. Pass Render to PdfArtworkPosterEdit.Rasterize.</summary>
public static class ArtworkPosterRenderer
{
    public static byte[] Render(PageScene scene,int width,int height,CancellationToken token=default)
    {
        ArgumentNullException.ThrowIfNull(scene);
        token.ThrowIfCancellationRequested();
        if (width is <=0 or >8192 || height is <=0 or >8192 || width*height>12_000_000 ||
            !(scene.Width>0 && scene.Height>0) || !double.IsFinite(scene.Width+scene.Height))
            throw new ArgumentOutOfRangeException(nameof(width));
        using var surface=SKSurface.Create(new SKImageInfo(width,height,SKColorType.Rgba8888,SKAlphaType.Premul))
            ?? throw new InvalidDataException("Unable to allocate a 3D poster.");
        var canvas=surface.Canvas;
        canvas.Clear(SKColors.Transparent);
        // Draw the retained PDF vector surface directly. A page renderer
        // normally paints white paper first, which would discard alpha.
        if (scene.Items is not [VectorCanvas vectors]) throw new InvalidDataException("Expected a PDF model scene.");
        canvas.Scale((float)(.75*width/scene.Width),(float)(.75*height/scene.Height));
        VectorDrawing.Draw(canvas,vectors,new SkiaStatistics(),null,true);
        token.ThrowIfCancellationRequested();
        using var image=surface.Snapshot();
        using var raw=new SKBitmap(width,height,SKColorType.Rgba8888,SKAlphaType.Unpremul);
        if (raw.IsNull || !image.ReadPixels(raw.Info,raw.GetPixels(),raw.RowBytes,0,0))
            throw new InvalidDataException("Unable to read a 3D poster.");
        return raw.GetPixelSpan().ToArray();
    }
}
