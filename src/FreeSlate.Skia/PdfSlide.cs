using System.Runtime.InteropServices;
using FreeSlate.Rendering;
using SkiaSharp;

namespace FreeSlate.Skia;

/// <summary>ISO 32000, 12.4.4.1. Opaque slides in a common device rectangle.
/// Input pixels and the destination are BGRA bytes on little-endian systems.</summary>
public sealed class PdfSlide
{
    readonly int[] pixels;
    public int Width { get; }
    public int Height { get; }
    public ReadOnlyMemory<int> Pixels => pixels;

    public PdfSlide(PageScene scene, int width, int height)
    {
        if (width < 1 || height < 1 || (long)width*height > 16_777_216)
            throw new ArgumentOutOfRangeException(nameof(width));
        (Width,Height) = (width,height);
        using var bitmap = new SKBitmap(width,height,SKColorType.Bgra8888,SKAlphaType.Premul);
        using var canvas = new SKCanvas(bitmap);
        canvas.Clear(SKColors.Black);
        double scale = Math.Min(width/scene.Width,height/scene.Height);
        canvas.Translate((float)((width-scene.Width*scale)/2),(float)((height-scene.Height*scale)/2));
        canvas.Scale((float)(scale*.75));
        SkiaScene.Draw(scene,canvas);
        canvas.Flush();
        pixels = MemoryMarshal.Cast<byte,int>(bitmap.GetPixelSpan()).ToArray();
    }

    /// <summary>Draw a transition at a fraction of its duration. Intermediate
    /// frames are deterministic and can be requested out of order.</summary>
    public void DrawTransition(PdfSlide previous, PdfPageTransition effect, double fraction, Span<int> output)
    {
        if (Width != previous.Width || Height != previous.Height || output.Length != pixels.Length)
            throw new ArgumentException("Expected matching presentation dimensions.");
        if (!double.IsFinite(fraction)) throw new ArgumentOutOfRangeException(nameof(fraction));
        var old = previous.pixels;
        if (effect.Style == "R" || effect.DurationSeconds <= 0 || fraction >= 1)
        {
            pixels.CopyTo(output);
            return;
        }
        if (fraction <= 0)
        {
            old.CopyTo(output);
            return;
        }

        int w = Width, h = Height;
        if (effect.Style == "Fade")
        {
            int alpha = (int)Math.Round(fraction*256), inverse = 256-alpha;
            for (int i = 0; i < pixels.Length; i++)
            {
                int a = old[i], b = pixels[i];
                int rb = unchecked(((a & 0xff00ff)*inverse + (b & 0xff00ff)*alpha + 0x800080) >> 8) & 0xff00ff;
                int g = (((a & 0xff00)*inverse + (b & 0xff00)*alpha + 0x8000) >> 8) & 0xff00;
                output[i] = unchecked((int)0xff000000) | rb | g;
            }
            return;
        }
        if (effect.Style is "Push" or "Cover" or "Uncover")
        {
            bool vertical = effect.DirectionDegrees == 270;
            int extent = vertical ? h : w;
            int move = (int)Math.Round(extent*fraction);
            int offset = vertical ? move*w : move, distance = vertical ? w*h : w;
            bool pushOld = effect.Style != "Cover", slideNew = effect.Style != "Uncover";
            for (int y = 0; y < h; y++)
            for (int x = 0; x < w; x++)
            {
                int i = y*w+x;
                output[i] = (vertical ? y : x) < move
                    ? pixels[slideNew ? i + distance - offset : i]
                    : old[pushOld ? i - offset : i];
            }
            return;
        }
        if (effect.Style == "Fly")
        {
            bool inward = effect.Motion != "O";
            var basePage = inward ? old : pixels;
            var movingPage = inward ? pixels : old;
            basePage.CopyTo(output);
            double distance = inward ? fraction-1 : fraction;
            double scale = 1 + (effect.Scale-1)*Math.Abs(distance);
            if (!(scale > 0) || !double.IsFinite(scale)) return;
            double cx = w*.5, cy = h*.5;
            if (effect.DirectionDegrees == 270) cy += distance*h*(1+effect.Scale)/2;
            if (effect.DirectionDegrees == 0) cx += distance*w*(1+effect.Scale)/2;
            for (int y = 0; y < h; y++)
            {
                int sy = (int)Math.Floor((y+.5-cy)/scale + h*.5);
                if ((uint)sy >= h) continue;
                for (int x = 0; x < w; x++)
                {
                    int sx = (int)Math.Floor((x+.5-cx)/scale + w*.5);
                    if ((uint)sx >= w) continue;
                    int src = sy*w+sx;
                    if (effect.Opaque || basePage[src] != movingPage[src]) output[y*w+x] = movingPage[src];
                }
            }
            return;
        }

        // Stable thresholds ensure that a dissolved pixel never changes back.
        static double Noise(int pos)
        {
            uint z = (uint)pos + 0x9e3779b9;
            z = (z ^ (z >> 16))*0x7feb352d;
            z = (z ^ (z >> 15))*0x846ca68b;
            return (z ^ (z >> 16)) / 4294967296.0;
        }
        bool alongX = effect.Dimension == "V", inwardMotion = effect.Motion != "O";
        double Sweep(double x,double y) => effect.DirectionDegrees switch
        {
            90 => 1-y, 180 => 1-x, 270 => y, 315 => (x+y)*.5, _ => x
        };
        for (int y = 0; y < h; y++)
        for (int x = 0; x < w; x++)
        {
            int i = y*w+x;
            double u = (x+.5)/w, v = (y+.5)/h;
            double band = alongX ? u : v;
            double threshold = effect.Style switch
            {
                "Blinds" => (band*8) % 1,
                "Split" => Math.Abs(band*2-1),
                "Box" => Math.Max(Math.Abs(u*2-1),Math.Abs(v*2-1)),
                "Wipe" => Sweep(u,v),
                "Dissolve" => Noise(i),
                "Glitter" => Sweep(u,v)*.7+Noise(i)*.3,
                _ => 0
            };
            if (inwardMotion && effect.Style is "Split" or "Box") threshold = 1-threshold;
            output[i] = threshold < fraction ? pixels[i] : old[i];
        }
    }
}
