using System.Runtime.InteropServices;
using System.Text.Json;
using FreeSlate;
using FreeSlate.Skia;
using SkiaSharp;

static class PlateCommand
{
    internal static int Run(string[] args, Func<string,PdfDocument> open)
    {
        bool simulate = args[0] == "simulate";
        int start = simulate ? 5 : 6;
        if (args.Length < start || !int.TryParse(args[2], out int page) || !int.TryParse(args[start-2], out int dpi)) return 2;
        var colors = new Dictionary<string,uint>(StringComparer.Ordinal);
        var options = new PdfPlateOptions { Dpi = dpi };
        bool threshold = false;
        string colorant = args[3];
        int? intent = null;
        for (int i = start; i < args.Length; i++)
            switch (args[i])
            {
                case "--halftones" when i+1 < args.Length:
                    var policy = args[++i] switch
                    {
                        "classic" => PdfHalftoneSelection.Classic,
                        "object" => PdfHalftoneSelection.ObjectBased,
                        _ => throw new ArgumentException("Expected classic or object for --halftones.")
                    };
                    options = options with { HalftoneSelection = policy };
                    break;
                case "--scan": options = options with { ScanConversion = true }; break;
                case "--dots": options = options with { Bilevel = true }; break;
                case "--levels" when i+1 < args.Length:
                    options = options with { ScreenLevels = int.Parse(args[++i]) };
                    break;
                case "--omit-traps": options = options with { OmitStoredTraps = true }; break;
                case "--trap-state" when i+1 < args.Length: options = options with { TrapAppearance = args[++i] }; break;
                case "--trapping" when i+1 < args.Length:
                    var job = JsonSerializer.Deserialize<PdfTrapJob>(args[++i], new JsonSerializerOptions
                    {
                        RespectNullableAnnotations = true, RespectRequiredConstructorParameters = true,
                        UnmappedMemberHandling = System.Text.Json.Serialization.JsonUnmappedMemberHandling.Disallow
                    }) ?? throw new ArgumentException("Expected a trapping job.");
                    options = options with { Trapping = job };
                    break;
                case "--spot-color" when simulate && i+2 < args.Length:
                    string name = args[++i], hex = args[++i];
                    if (hex.Length != 6 || !hex.All(char.IsAsciiHexDigit) || !colors.TryAdd(name,Convert.ToUInt32(hex,16)))
                        throw new ArgumentException("Expected a unique spot name and six hexadecimal digits.");
                    break;
                case "--spots" when !simulate && i+1 < args.Length:
                    var names = args[++i].Split(',', StringSplitOptions.RemoveEmptyEntries);
                    options = options with { AvailableSpots = new HashSet<string>(names, StringComparer.Ordinal) };
                    break;
                case "--box" when i+1<args.Length:
                    options=options with { Box=Enum.Parse<PdfPageBox>(args[++i],true) };
                    break;
                case "--profile" when i+1 < args.Length:
                    options = options with { DeviceProfile = new PdfColorProfile(File.ReadAllBytes(args[++i])) };
                    break;
                case "--output-intent" when i+1 < args.Length:
                    intent = int.Parse(args[++i]);
                    options = options with { UseOutputIntent = true };
                    break;
                case "--gain": options = options with { SimulateDotGain = true }; break;
                case "--calibration" when !simulate && i+1 < args.Length:
                    var data = Convert.FromHexString(args[++i]);
                    options = options with { Calibration = new Dictionary<string,byte[]> { [colorant] = data } };
                    break;
                case "--threshold" when i+1 < args.Length:
                    threshold = true;
                    options = options with { DefaultThreshold = ushort.Parse(args[++i]) };
                    break;
                default: return 2;
            }
        if (threshold && options.ScreenLevels == null) options = options with { Bilevel = true };
        using var document = open(args[1]);
        document.OutputIntentIndex = intent;
        if (simulate)
        {
            var proof = document.SimulateSeparations(page, options, colors);
            var bytes=proof.Png();
            using var destination = new FileStream(args[4],FileMode.CreateNew,FileAccess.Write);
            destination.Write(bytes);
            Console.WriteLine(JsonSerializer.Serialize(new { proof.Width, proof.Height, proof.Dpi, proof.Profiled,
                proof.OutputIntentIndex, proof.Colorants, proof.Limitations, proof.Bilevel, proof.ScreenLevels, Separations=document.PageSeparations(page) }));
            return 0;
        }
        var plane = document.RenderPlate(page, colorant, options);
        var values = plane.Dots ?? plane.Ink;
        using var bitmap = new SKBitmap(plane.Width, plane.Height, SKColorType.Gray8, SKAlphaType.Opaque);
        // Positive paper proof. The public API returns ink amounts.
        var samples = new byte[bitmap.RowBytes*plane.Height];
        for (int y = 0; y < plane.Height; y++)
            for (int x = 0; x < plane.Width; x++)
                samples[y*bitmap.RowBytes+x] = (byte)(255-values[y*plane.Width+x]);
        Marshal.Copy(samples, 0, bitmap.GetPixels(), samples.Length);
        using var image = bitmap.Encode(SKEncodedImageFormat.Png, 100);
        using var output = new FileStream(args[5], FileMode.CreateNew, FileAccess.Write);
        image.SaveTo(output);
        Console.WriteLine(JsonSerializer.Serialize(new { plane.Colorant, plane.ColorantLabel, plane.Width, plane.Height, plane.Dpi,
            plane.Screens, plane.TransferFunctions, plane.SpotNames, plane.Limitations, Bilevel = plane.ScreenLevels == 2, plane.ScreenLevels, Separations=document.PageSeparations(page) }));
        return 0;
    }
}
