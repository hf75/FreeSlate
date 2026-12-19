using System.Runtime.InteropServices;
using System.Text.Json;
using FreeSlate;
using FreeSlate.Skia;
using SkiaSharp;

static class HalftoneCommand
{
    static int Levels(string[] args)
    {
        if (args.Length is not (7 or 8) || !int.TryParse(args[2], out int page) ||
            !int.TryParse(args[4], out int dpi) || !int.TryParse(args[5], out int width) ||
            !int.TryParse(args[6], out int levels)) return 2;
        using var pdf = PdfDocument.Open(args[1], Environment.GetEnvironmentVariable("FREESLATE_PDF_PASSWORD"));
        var samples = JsonSerializer.Deserialize<ushort[]>(Console.In.ReadLine() ?? "");
        if (samples is not { Length: > 0 and <= 1_048_576 }) return 2;
        var result = pdf.ScreenHalftoneLevels(page, args[3], dpi, width, samples, levels,
            args.Length == 8 ? args[7] : "Gray");
        Console.WriteLine(JsonSerializer.Serialize(result));
        return 0;
    }

    public static int Run(string[] args)
    {
        if (args[0] == "screen-levels") return Levels(args);
        if (args.Length is not (6 or 7) || !int.TryParse(args[2], out int page) ||
            !int.TryParse(args[4], out int dpi) || dpi is < 1 or > 9600) return 2;
        using var pdf = PdfDocument.Open(args[1], Environment.GetEnvironmentVariable("FREESLATE_PDF_PASSWORD"));
        var (w,h) = pdf.Size(page);
        int width = (int)Math.Ceiling(w*dpi/72), height = (int)Math.Ceiling(h*dpi/72);
        if (width is <= 0 or > 65536 || height is <= 0 or > 65536 || width*(long)height > 40_000_000)
            throw new InvalidDataException("Halftone preview exceeds raster limits.");
        var plane = new ushort[width*height];
        using (var source = new SKBitmap(width, height, SKColorType.Rgba8888, SKAlphaType.Premul))
        using (var canvas = new SKCanvas(source))
        {
            canvas.Clear(SKColors.White);
            canvas.Scale(dpi/96f);
            SkiaScene.Draw(pdf.Scene(page), canvas);
            canvas.Flush();
            var pixels = source.GetPixelSpan();
            for (int i = 0; i < plane.Length; i++)
            {
                int j = i*4;
                plane[i] = (ushort)((257*(30*pixels[j]+59*pixels[j+1]+11*pixels[j+2])+50)/100);
            }
        }
        byte[] proof = pdf.ScreenHalftone(page, args[3], dpi, width, plane, args.Length == 7 ? args[6] : "Gray");
        using var bitmap = new SKBitmap(width, height, SKColorType.Gray8, SKAlphaType.Opaque);
        Marshal.Copy(proof, 0, bitmap.GetPixels(), proof.Length);
        using var data = bitmap.Encode(SKEncodedImageFormat.Png, 100);
        using var output = new FileStream(args[5], FileMode.CreateNew, FileAccess.Write);
        data.SaveTo(output);
        return 0;
    }
}
