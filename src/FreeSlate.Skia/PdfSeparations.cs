using FreeSlate.Pdf;
using FreeSlate.Rendering;
using SkiaSharp;

namespace FreeSlate.Skia;

/// <summary>Policy for selecting halftones and transfer curves at a composited
/// pixel. Classic follows 11.7.5.2. ObjectBased opts into Annex N.3.</summary>
public enum PdfHalftoneSelection { Classic, ObjectBased }

/// <summary>Device choices for a local separation proof. Calibration tables
/// map ink amounts, 0 to 255. The bilevel default is 50% additive lightness.</summary>
public sealed record PdfPlateOptions
{
    public int Dpi { get; init; } = 300;
    /// <summary>Use BleedBox for a production proof, or a specific frame for
    /// imposition. The normal viewer frame is the default.</summary>
    public PdfPageBox Box { get; init; } = PdfPageBox.CropBox;
    /// <summary>Null accepts every spot ink. An empty set describes a process-only press.</summary>
    public IReadOnlySet<string>? AvailableSpots { get; init; }
    /// <summary>Optional local CMYK press profile, or Gray for a monochrome proof.</summary>
    public PdfColorProfile? DeviceProfile { get; init; }
    /// <summary>Use the document's selected output intent, or index 0, as the destination.</summary>
    public bool UseOutputIntent { get; init; }
    internal bool NativeProcessProfile { get; init; }
    public bool SimulateDotGain { get; init; }
    public PdfTrapJob? Trapping { get; init; }
    public bool Bilevel { get; init; }
    /// <summary>Optional 2..256 equally spaced codes per plate. Bilevel selects
    /// two codes. Leave both unset for continuous-tone output.</summary>
    public int? ScreenLevels { get; init; }
    internal int? SelectedLevels => ScreenLevels ?? (Bilevel ? 2 : null);
    public PdfHalftoneSelection HalftoneSelection { get; init; } = PdfHalftoneSelection.Classic;
    /// <summary>Use half-open device-pixel coverage for paths and clips and centre sampling for images.</summary>
    public bool ScanConversion { get; init; }
    public bool OmitStoredTraps { get; init; }
    public string? TrapAppearance { get; init; }
    public ushort DefaultThreshold { get; init; } = 32768;
    public IReadOnlyDictionary<string,byte[]> Calibration { get; init; } =
        System.Collections.ObjectModel.ReadOnlyDictionary<string,byte[]>.Empty;
}

/// <summary>Row-major ink amounts (0 paper, 255 solid). The optional dots
/// use the same polarity, after the selected threshold or spot screen.</summary>
public sealed record PdfPlate(string Colorant, int Width, int Height, int Dpi, byte[] Ink, byte[]? Dots,
    int Screens, int TransferFunctions, IReadOnlyList<string> SpotNames, IReadOnlyList<string> Limitations)
{
    /// <summary>Level count used to screen Dots. Dots holds ink scaled to 0..255.</summary>
    public int? ScreenLevels { get; init; }
    /// <summary>For display only. Select the plate using the exact Colorant identifier.</summary>
    public string ColorantLabel => PdfNameText.Display(Colorant);
}

public static partial class PdfSeparations
{
    sealed record Plane(PdfPlate Plate, PrintDevice Device, ushort[] Regions);

    /// <summary>Render a set of continuous-tone or screened separations including all
    /// named inks actually encountered on this page. Optional trapping uses the
    /// complete ink vector and is finished before device transfer and screening.</summary>
    public static IReadOnlyList<PdfPlate> RenderPlates(this PdfDocument source, int page,
        PdfPlateOptions? options = null, CancellationToken cancellationToken = default)
        => RenderSet(source, page, options ?? new(), null, cancellationToken);

    static IReadOnlyList<PdfPlate> RenderSet(PdfDocument source, int page, PdfPlateOptions options,
        string? extra, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        RequirePlateAccess(source);
        var stored=source.ActiveSeparations(page);
        if (stored.Count>0) return StoredSet(source,stored,options,extra,cancellationToken);
        List<Plane> planes = [];
        string[] process = ["Cyan", "Magenta", "Yellow", "Black"];
        var first = RenderPlane(source, page, "Cyan", options, cancellationToken);
        planes.Add(first);
        var inks = process.Concat(first.Plate.SpotNames);
        if (extra != null) inks = inks.Append(extra);
        var unique = inks.Distinct(StringComparer.Ordinal).ToList();
        if (unique.Count > 36 || (long)first.Plate.Ink.Length*unique.Count > 80_000_000)
            throw new InvalidDataException("Plate set raster limit.");
        if (options.Trapping != null && !options.OmitStoredTraps && source.ActiveTraps(page).Count > 0)
            throw new InvalidOperationException("Omit the stored traps explicitly before regenerating.");
        foreach (var colorant in unique.Skip(1))
            planes.Add(RenderPlane(source, page, colorant, options, cancellationToken));
        if (options.Trapping is { } ticket)
            Trap(planes, ticket, cancellationToken);
        return planes.Select(plane => Finish(plane, options)).ToList().AsReadOnly();
    }

    /// <summary>Render one CMYK process colorant, a named spot ink or the
    /// monochrome Gray device. The result is reusable raster data.</summary>
    public static PdfPlate RenderPlate(this PdfDocument source, int page, string colorant,
        PdfPlateOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrEmpty(colorant);
        if (colorant is "None" or "All") throw new ArgumentException("Expected a physical colorant.", nameof(colorant));
        options ??= new();
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        RequirePlateAccess(source);
        if (options.Trapping==null && source.ActiveSeparations(page) is { Count:>0 } stored)
        {
            var match=StoredPlate(stored,colorant);
            return Finish(RenderPlane(source,match.Page,colorant,options,cancellationToken,true),options);
        }
        if (options.Trapping == null) return Finish(RenderPlane(source, page, colorant, options, cancellationToken), options);
        if (colorant == "Gray") throw new ArgumentException("Trapping requires multiple inks.");
        return RenderSet(source, page, options, colorant, cancellationToken).Single(plate => plate.Colorant == colorant);
    }

    static void RequirePlateAccess(PdfDocument source)
    {
        if (!source.AccessRights.CanPrintHighQuality || !source.AccessRights.CanCopy)
            throw new UnauthorizedAccessException("Plate export requires copy and high quality print permission.");
    }

    static PdfPageSeparation StoredPlate(IReadOnlyList<PdfPageSeparation> stored,string name)
    {
        var found=stored.Where(p=>p.DeviceColorant==name).Take(2).ToArray();
        if (found.Length!=1)
            throw new ArgumentException("Expected exactly one stored separation for the requested colourant.",nameof(name));
        return found[0];
    }

    static IReadOnlyList<PdfPlate> StoredSet(PdfDocument source,IReadOnlyList<PdfPageSeparation> stored,
        PdfPlateOptions options,string? extra,CancellationToken token)
    {
        if (options.Trapping!=null)
            throw new InvalidOperationException("Apply trapping to the composite page before preseparation.");
        if (stored.Count>36) throw new InvalidDataException("Plate set raster limit.");
        if (extra!=null) StoredPlate(stored,extra);
        var names=new HashSet<string>(StringComparer.Ordinal);
        var planes=new List<Plane>();
        foreach (var member in stored)
        {
            token.ThrowIfCancellationRequested();
            if (!names.Add(member.DeviceColorant))
                throw new InvalidDataException("Ambiguous duplicate colourant in stored group.");
            if (source.Size(member.Page,options.Box)!=source.Size(stored[0].Page,options.Box))
                throw new InvalidDataException("Stored plate dimensions do not match.");

            var next=RenderPlane(source,member.Page,member.DeviceColorant,options,token,true);
            if ((long)next.Plate.Ink.Length*stored.Count>80_000_000)
                throw new InvalidDataException("Plate set raster limit.");
            planes.Add(next);
        }

        return planes.Select(plane=>Finish(plane,options)).ToList().AsReadOnly();
    }

    static PdfPlate Finish(Plane target, PdfPlateOptions options)
    {
        var (plate, device, regions) = target;
        device.Transfer(plate.Ink, regions, options.Calibration.GetValueOrDefault(plate.Colorant));
        return options.SelectedLevels is int levels
            ? plate with { Dots = device.Screen(plate.Ink, regions, plate.Width, options.DefaultThreshold, levels),
                ScreenLevels = levels }
            : plate;
    }

    static Plane RenderPlane(PdfDocument source, int page, string colorant,
        PdfPlateOptions options, CancellationToken cancellationToken, bool separated = false)
    {
        cancellationToken.ThrowIfCancellationRequested();
        int dpi = options.Dpi;
        if (dpi is < 1 or > 9600) throw new ArgumentOutOfRangeException(nameof(options.Dpi));
        if (!Enum.IsDefined(options.HalftoneSelection)) throw new ArgumentOutOfRangeException(nameof(options.HalftoneSelection));
        if (options.ScreenLevels is < 2 or > 256) throw new ArgumentOutOfRangeException(nameof(options.ScreenLevels));
        if (options.Bilevel && options.ScreenLevels is > 2)
            throw new ArgumentException("Bilevel screening requires two levels.");
        if (options.DefaultThreshold == 0) throw new ArgumentOutOfRangeException(nameof(options.DefaultThreshold));
        if (options.DeviceProfile != null && options.UseOutputIntent)
            throw new ArgumentException("Select only one destination profile.");
        bool storedSpot=separated && colorant is not ("Gray" or "Cyan" or "Magenta" or "Yellow" or "Black");
        if (storedSpot && options.AvailableSpots!=null && !options.AvailableSpots.Contains(colorant))
            throw new InvalidOperationException("The selected press does not carry the stored spot colourant.");
        var profile = separated ? null : options.UseOutputIntent ? source.OutputIntentProfile(page, source.OutputIntentIndex ?? 0) : options.DeviceProfile;
        if (profile is { } target && target.ColorSpace != (colorant == "Gray" ? "GRAY" : "CMYK"))
            throw new ArgumentException("ICC profile does not match the physical device.");
        var calibration = options.Calibration.GetValueOrDefault(colorant);
        if (calibration != null && calibration.Length != 256) throw new ArgumentException("Expected 256 calibration entries.");
        var (w,h) = source.Size(page,options.Box);
        int width = checked((int)Math.Ceiling(w*dpi/72)), height = checked((int)Math.Ceiling(h*dpi/72));
        if (width is <= 0 or > 65_536 || height is <= 0 or > 65_536 || (long)width*height > 40_000_000)
            throw new InvalidDataException("Plate raster limit.");

        var (scene, channel) = source.PreparePlate(page, colorant, dpi, options.SimulateDotGain,
            options.OmitStoredTraps, options.TrapAppearance, options.AvailableSpots, profile, options.UseOutputIntent || options.NativeProcessProfile, cancellationToken,
            separated, options.Box, options.HalftoneSelection == PdfHalftoneSelection.ObjectBased);
        if (storedSpot) channel.Named.Add(colorant);
        var ink = new byte[width*height];
        ushort[] regions = new ushort[ink.Length];
        var stats = new SkiaStatistics();
        void Paint(VectorCanvas pageScene, bool ids)
        {
            cancellationToken.ThrowIfCancellationRequested();
            // Preserve precision across nested blends. Region identifiers are
            // discrete 16-bit integers encoded in two 8-bit components.
            using var bitmap = new SKBitmap(width, height, ids ? SKColorType.Rgba8888 : SKColorType.RgbaF16, SKAlphaType.Premul);
            if (bitmap.IsNull) throw new InvalidDataException("Cannot allocate the plate raster.");
            using var canvas = new SKCanvas(bitmap);
            canvas.Clear(ids ? SKColors.Black : SKColors.White);
            canvas.Scale(dpi/96f);
            VectorDrawing.Draw(canvas, pageScene, stats, null, true, ids,
                options.ScanConversion ? new PdfScanConverter(width,height,cancellationToken) : null);
            canvas.Flush();
            if (stats.Pictures > 0) throw new InvalidDataException("Incomplete image coverage in plate rendering.");
            var pixels = bitmap.GetPixelSpan();
            var linear = System.Runtime.InteropServices.MemoryMarshal.Cast<byte,Half>(pixels);
            for (int i = 0; i < ink.Length; i++)
            {
                if ((i & 65535) == 0) cancellationToken.ThrowIfCancellationRequested();
                int at = 4*i;
                if (ids) regions[i] = (ushort)((pixels[at+1] << 8) | pixels[at+2]);
                else ink[i] = (byte)Math.Round(Math.Clamp(1 - (float)linear[at], 0, 1)*255);
            }
        }
        Paint(scene, false);
        if (channel.Regions != null) Paint(channel.Regions, true);
        channel.Regions = null;
        return new(new(colorant, width, height, dpi, ink, null, channel.ScreenCount, channel.TransferCount,
            channel.Named.Order(StringComparer.Ordinal).ToList().AsReadOnly(),
            channel.Limitations.Order(StringComparer.Ordinal).ToList().AsReadOnly()), channel, regions);
    }
}
