using FreeSlate.Pdf;
using FreeSlate.Rendering;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    internal (VectorCanvas Canvas, PrintDevice Device) PreparePlate(int page, string colorant, int dpi, bool gain,
        bool omitTraps, string? selectedTrap, IReadOnlySet<string>? spots, PdfColorProfile? profile, bool nativeIntent, CancellationToken token, bool separated = false,
        PdfPageBox box=PdfPageBox.CropBox, bool objectBased=false)
    {
        if (IgnoreLegacyPrepress)
        {
            if (selectedTrap != null)
                throw new NotSupportedException("Stored trap selection is disabled by the reading policy.");
            omitTraps = true;
        }
        IReadOnlyList<PdfTrapNetwork> stored = IgnoreLegacyPrepress ? [] : ReadTraps(page);
        if (!omitTraps && stored.Any(t => t.Status is "Stale" or "Invalid" or "Unverified"))
            throw new InvalidDataException("A stored trap network is invalid or out of date.");
        if (selectedTrap != null && (omitTraps || !stored.SelectMany(t => t.Alternatives).Any(a => a.State == selectedTrap)))
            throw new ArgumentException("Expected a defined trap appearance state.", nameof(selectedTrap));
        var device = new PrintDevice(file, colorant, dpi, token)
            { ObjectBased = objectBased, Preseparated = separated, SimulateDotGain = gain, OmitStoredTraps = omitTraps, SelectedTrap = selectedTrap, AvailableSpots = spots, Profile = profile, NativeOutputIntent = nativeIntent };
        var result = DisplayPageForUsage(page, "Print", device, box);
        if (device.NeedsReplay)
        {
            // The first pass preserves the selector plane, including markings
            // inside an opaque group. Only the colour plane changes on replay.
            token.ThrowIfCancellationRequested();
            device.ComponentReplay = true;
            result = DisplayPageForUsage(page,"Print",device,box);
        }
        return (result.Scene.Items.OfType<VectorCanvas>().Single(), device);
    }

    /// <summary>Apply a page ExtGState's HT screen to one row-major device plane.
    /// Input ranges from black (0) to white (65535). Output is 0 or 255 per sample.
    /// The caller selects the plane and resolution. A component's TransferFunction
    /// runs before thresholding. No implicit plate separation or printer access.</summary>
    public byte[] ScreenHalftone(int page, string stateName, int dpi, int width, ReadOnlySpan<ushort> samples,
        string colorant = "Gray", CancellationToken cancellationToken = default)
    {
        ValidatePlane(stateName, colorant, dpi, width, samples.Length, cancellationToken);
        var dots = new byte[samples.Length];
        ScreenPlane(page, stateName, colorant, dpi, width, samples, 2, dots, default, cancellationToken);
        return dots;
    }

    /// <summary>Apply a page screen to additive 16-bit samples. Returns device
    /// codes from 0 (black) to levels minus one (white), without expanding to
    /// the full 16-bit range. The device can have 2 to 65536 equally spaced levels.</summary>
    public ushort[] ScreenHalftoneLevels(int page, string stateName, int dpi, int width, ReadOnlySpan<ushort> samples,
        int levels, string colorant = "Gray", CancellationToken cancellationToken = default)
    {
        if (levels is < 2 or > 65536) throw new ArgumentOutOfRangeException(nameof(levels));
        ValidatePlane(stateName, colorant, dpi, width, samples.Length, cancellationToken);
        var codes = new ushort[samples.Length];
        ScreenPlane(page, stateName, colorant, dpi, width, samples, levels, default, codes, cancellationToken);
        return codes;
    }

    void ValidatePlane(string stateName, string colorant, int dpi, int width, int length, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        CheckExtraction();
        ArgumentException.ThrowIfNullOrEmpty(stateName);
        ArgumentException.ThrowIfNullOrEmpty(colorant);
        if (dpi is < 1 or > 9600) throw new ArgumentOutOfRangeException(nameof(dpi));
        if (width <= 0 || length is 0 or > 40_000_000 || length % width != 0)
            throw new ArgumentException("Expected a complete plane of at most 40 million samples.", "samples");
    }

    void ScreenPlane(int page, string stateName, string colorant, int dpi, int width, ReadOnlySpan<ushort> samples,
        int levels, Span<byte> dots, Span<ushort> codes, CancellationToken cancellationToken)
    {
        var states = file.Dictionary(Page(page).Resources.Get("ExtGState"));
        var state = file.Dictionary(states?.Get(stateName));
        var definition = file.Resolve(state?.Get("HT"));
        if (definition is not (Dict or "Default"))
            throw new InvalidDataException("An explicit HT screen is required for a proof.");
        var ht = definition as Dict;
        int x = 0, y = 0;
        if (Version == "2.0" && file.Numbers(state!.Get("HTO")) is [var u, var v])
        {
            var m = Page(page).Transform;
            x = PdfScreen.Origin(m.A*u + m.C*v + m.E, dpi);
            y = PdfScreen.Origin(m.B*u + m.D*v + m.F, dpi);
        }
        var transfer = file.Suppresses(Pdf20ReadingPolicy.IgnoreLegacyTransferFunctions)
            ? null : file.Resolve(state!.Get("TR2")) ?? state.Get("TR");
        PdfScreen.Apply(file, ht, colorant, dpi, width, samples, levels, dots, codes, cancellationToken,
            transfer, x, y);
    }
}
