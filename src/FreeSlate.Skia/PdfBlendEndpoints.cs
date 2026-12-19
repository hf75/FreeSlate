using FreeSlate.Rendering;
using SkiaSharp;

namespace FreeSlate.Skia;

// Skia's built-in Dodge and Burn follow the PDF 2.0 convention. Only
// PDF 1.x needs a custom blender. Both inputs and the result are premultiplied.
internal static class PdfBlendEndpoints
{
    static readonly Lazy<SKRuntimeEffect> Dodge = new(() => Create(true));
    static readonly Lazy<SKRuntimeEffect> Burn = new(() => Create(false));

    static SKRuntimeEffect Create(bool dodge)
    {
        const string program = """
            float channel(float b, float s) {
                if (DODGE) {
                    if (s >= 1.0) return 1.0;
                    return min(1.0, b / (1.0 - s));
                }
                if (s <= 0.0) return 0.0;
                return 1.0 - min(1.0, (1.0 - b) / s);
            }
            half4 main(half4 source, half4 dest) {
                if (source.a <= 0.0) return dest;
                if (dest.a <= 0.0) return source;
                float3 s = float3(source.rgb) / float(source.a);
                float3 b = float3(dest.rgb) / float(dest.a);
                float3 overlap = float3(channel(b.r,s.r),channel(b.g,s.g),channel(b.b,s.b));
                float a = float(source.a), d = float(dest.a);
                float3 rgb = float3(source.rgb)*(1.0-d) + float3(dest.rgb)*(1.0-a) + a*d*overlap;
                return half4(rgb, a+d*(1.0-a));
            }
            """;
        return SKRuntimeEffect.CreateBlender(program.Replace("DODGE", dodge ? "true" : "false"), out var error)
            ?? throw new InvalidDataException("Unable to prepare PDF blend mode. " + error);
    }

    internal static SKBlender Make(string blend) =>
        (blend == "color-dodge" ? Dodge : Burn).Value.ToBlender()
        ?? throw new InvalidDataException("Unable to create the requested PDF blend mode.");

    // A runtime blender cannot be serialized by the vector backend. Nor
    // should a 2.0 endpoint rule be silently reinterpreted in a 1.7 file.
    internal static bool Project(PageScene page, string? version) =>
        page.Items.OfType<VectorCanvas>().Any(x => x.ModernBlendEndpoints is bool modern &&
            (!modern || version != "2.0"));

    internal static void Draw(PageScene page, SKCanvas target, float dpi, SkiaStatistics? stats, CancellationToken token)
    {
        double scale = dpi > 0 ? dpi/72d : 300d/72;
        scale = Math.Min(scale, Math.Min(16384/Math.Max(page.Width,page.Height),
            Math.Sqrt(40_000_000/(page.Width*page.Height))));
        int width = Math.Max(1, (int)Math.Ceiling(page.Width * scale));
        int height = Math.Max(1, (int)Math.Ceiling(page.Height * scale));
        if ((long)width*height > 40_032_768) throw new InvalidDataException("PDF blend projection limit.");
        using var bitmap = new SKBitmap(width,height,SKColorType.Rgba8888,SKAlphaType.Premul);
        if (bitmap.IsNull) throw new InvalidDataException("Cannot allocate the PDF blend projection.");
        using var canvas = new SKCanvas(bitmap);
        canvas.Clear(SKColors.White);
        canvas.Scale((float)(width*.75/page.Width),(float)(height*.75/page.Height));
        int missing = stats?.Pictures ?? 0;
        stats ??= new();
        SkiaScene.Draw(page,canvas,stats);
        canvas.Flush();
        token.ThrowIfCancellationRequested();
        if (missing != stats.Pictures) throw new InvalidDataException("Incomplete image coverage in PDF blend projection.");
        using var source = SKImage.FromBitmap(bitmap);
        target.DrawImage(source,SKRect.Create((float)(page.Width*96/72),(float)(page.Height*96/72)),
            new SKSamplingOptions(SKFilterMode.Linear));
    }
}
