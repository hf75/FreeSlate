using FreeSlate.Pdf;
using SkiaSharp;

namespace FreeSlate.Skia;

/// <summary>A simulated press output on white paper. Rgb contains packed
/// row-major sRGB triples. Separations are combined in linear D50 XYZ.</summary>
public sealed record PdfSeparationPreview(int Width, int Height, int Dpi, byte[] Rgb, bool Bilevel,
    bool Profiled, int? OutputIntentIndex, IReadOnlyList<string> Colorants, IReadOnlyList<string> Limitations)
{
    /// <summary>Number of levels per screened plate, or null for continuous tone.</summary>
    public int? ScreenLevels { get; init; }
    /// <summary>Encode the combined press proof as a display PNG.</summary>
    public byte[] Png()
    {
        if (Width<=0 || Height<=0 || (long)Width*Height>40000000 || Rgb.Length!=Width*Height*3)
            throw new InvalidDataException("Invalid proof dimensions.");
        using var image=new SKBitmap(Width,Height,SKColorType.Rgba8888,SKAlphaType.Opaque);
        if (image.IsNull) throw new InvalidDataException("Cannot allocate the proof bitmap.");
        var pixels=image.GetPixelSpan();
        for (int i=0;i<Width*Height;i++)
        {
            Rgb.AsSpan(i*3,3).CopyTo(pixels[(i*4)..]);
            pixels[i*4+3]=255;
        }
        using var encoded=image.Encode(SKEncodedImageFormat.Png,100);
        return encoded.ToArray();
    }
}

public static partial class PdfSeparations
{
    /// <summary>Simulate the device's separations on an sRGB display (ISO 32000-2 10.8.3).
    /// The press has CMYK plus any caller-supplied solid spot colours, in 0xRRGGBB.
    /// Other spot inks use their PDF alternates. By default the first local CMYK
    /// output condition is used if present. No external profile is downloaded.</summary>
    public static PdfSeparationPreview SimulateSeparations(this PdfDocument source, int page,
        PdfPlateOptions? options = null, IReadOnlyDictionary<string,uint>? spotColors = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        options ??= new();
        if (options.UseOutputIntent && options.DeviceProfile != null)
            throw new ArgumentException("Select only one destination profile.");
        var solids = new Dictionary<string,uint>(StringComparer.Ordinal);
        if (spotColors != null)
        {
            foreach (var (name,color) in spotColors)
            {
                if (solids.Count >= 32 || color > 0xffffff || string.IsNullOrEmpty(name) ||
                    name is "Cyan" or "Magenta" or "Yellow" or "Black" or "Gray" or "None" or "All")
                    throw new ArgumentException("Expected up to 32 spot names and 24-bit sRGB colours.",nameof(spotColors));
                solids.Add(name,color);
            }
        }
        var available = options.AvailableSpots ?? new HashSet<string>(solids.Keys,StringComparer.Ordinal);
        if (available.Any(name => !solids.ContainsKey(name)))
            throw new ArgumentException("Provide a solid colour for every available spot.",nameof(spotColors));

        string[] process = ["Cyan","Magenta","Yellow","Black"];
        var profile = options.DeviceProfile;
        int? index = null;
        string[] names = [];
        if (options.UseOutputIntent || profile == null && source.OutputIntentIndex != null)
        {
            index = source.OutputIntentIndex ?? 0;
            profile = source.OutputIntentProfile(page,index.Value);
        }
        else if (profile == null) (profile,index,names) = source.SimulationCondition(page);
        if (profile != null && profile.ColorSpace != "CMYK")
            throw new ArgumentException("The simulated press requires a CMYK profile.");
        RequirePlateAccess(source);
        var stored = source.ActiveSeparations(page);
        var press = options with
        {
            DeviceProfile = profile, NativeProcessProfile = index != null && profile != null,
            UseOutputIntent = false, AvailableSpots = stored.Count==0 ? available : null
        };
        var plates = source.RenderPlates(page,press,cancellationToken);
        var first = plates[0];
        var limitations = new HashSet<string>(plates.SelectMany(p => p.Limitations),StringComparer.Ordinal);
        if (index != null && profile == null)
            limitations.Add("No local output profile. Using nominal CMYK on white paper.");
        if (names.Length != 0 && !names.SequenceEqual(process))
            limitations.Add("The output intent has a nonstandard colourant list. The process plates are CMYK.");

        // One independent tone ramp per separation. Use a unit white matte
        // in each XYZ channel, then restore the D50 scale only once, after
        // multiplication. No gamma encoding or clipping through display RGB
        // between the individual profiled colourants and the final blend.
        var icc = profile?.Get("RelativeColorimetric",false,false);
        var white = IccProfile.LinearPcs(1,1,1);
        var ramps = new (double X,double Y,double Z)[plates.Count][];
        var samples = new byte[plates.Count][];
        for (int channel = 0; channel < plates.Count; channel++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var plane = plates[channel];
            samples[channel] = plane.Dots ?? plane.Ink;
            var ramp = ramps[channel] = new (double,double,double)[256];
            ramp[0] = (1,1,1);
            int k = Array.IndexOf(process,plane.Colorant);
            var device = new double[4];
            bool specified=solids.TryGetValue(plane.Colorant,out uint color);
            var alternate=stored.Count==0 || specified ? null : source.SeparationRamp(stored[channel],cancellationToken);
            if (stored.Count>0 && k<0 && !specified && alternate==null && plane.Colorant!="Gray")
                limitations.Add("A stored spot has no alternate definition. Previewed as black.");
            var solid = IccProfile.SrgbPcs((color>>16)/255d,(color>>8&255)/255d,(color&255)/255d);
            for (int i = 1; i < 256; i++)
            {
                double t = i/255d;
                (double X,double Y,double Z) xyz;
                if (alternate!=null)
                {
                    uint sample=alternate[i];
                    xyz=IccProfile.SrgbPcs((sample>>16)/255d,(sample>>8&255)/255d,(sample&255)/255d);
                }
                else if (k < 0)
                    xyz = (white.X+(solid.X-white.X)*t,1+(solid.Y-1)*t,white.Z+(solid.Z-white.Z)*t);
                else if (icc != null)
                {
                    device[k] = t;
                    xyz = icc.Pcs(device);
                }
                else
                {
                    // Nominal process inks have a single independent axis
                    // in the unprofiled CMYK to DeviceRGB conversion.
                    xyz = IccProfile.SrgbPcs(k is 0 or 3 ? 1-t : 1,
                        k is 1 or 3 ? 1-t : 1, k is 2 or 3 ? 1-t : 1);
                }
                if (!double.IsFinite(xyz.X+xyz.Y+xyz.Z)) throw new InvalidDataException("Invalid colourant transform.");
                ramp[i] = (Math.Clamp(xyz.X/white.X,0,1),Math.Clamp(xyz.Y,0,1),Math.Clamp(xyz.Z/white.Z,0,1));
            }
        }

        var rgb = new byte[first.Ink.Length*3];
        for (int i = 0; i < first.Ink.Length; i++)
        {
            if ((i & 16383) == 0) cancellationToken.ThrowIfCancellationRequested();
            double x = white.X, y = 1, z = white.Z;
            for (int j = 0; j < samples.Length; j++)
            {
                var ink = samples[j][i];
                if (ink == 0) continue;
                var m = ramps[j][ink];
                x *= m.X; y *= m.Y; z *= m.Z;
            }
            uint encoded = IccProfile.PcsRgb(x,y,z);
            rgb[i*3] = (byte)(encoded>>16);
            rgb[i*3+1] = (byte)(encoded>>8);
            rgb[i*3+2] = (byte)encoded;
        }
        return new(first.Width,first.Height,first.Dpi,rgb,first.ScreenLevels == 2,profile != null,index,
            plates.Select(p => p.Colorant).ToList().AsReadOnly(),limitations.Order(StringComparer.Ordinal).ToList().AsReadOnly())
            { ScreenLevels = first.ScreenLevels };
    }
}
