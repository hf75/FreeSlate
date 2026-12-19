using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

// One subtractive plate. The scene uses additive lightness for blending.
// A second, integer-valued raster records the topmost elementary object.
// ISO 32000-2 11.7.5.2 then selects a screen independently on each plate.
internal sealed partial class PrintDevice(PdfFile file, string colorant, int dpi, CancellationToken token)
{
    internal string Colorant => colorant;
    internal int Dpi => dpi;
    internal void CheckCancellation() => token.ThrowIfCancellationRequested();
    internal bool ComponentReplay { get; set; }
    internal bool Preseparated { get; init; }
    internal bool NeedsReplay { get; set; }
    internal bool NativePage { get; set; }
    internal bool UsesBlend { get; set; }
    internal bool UsesOverprint { get; set; }

    internal bool EnterGroup()
    {
        if (!Process && !Monochrome) return false;
        NeedsReplay = true;
        return ComponentReplay;
    }

    internal IReadOnlySet<string>? AvailableSpots { get; init; }
    internal bool NativeOutputIntent { get; init; }
    internal PdfColorProfile? Profile { get; init; }
    internal bool SimulateDotGain { get; init; }
    internal bool OmitStoredTraps { get; init; }
    internal string? SelectedTrap { get; init; }
    internal bool Monochrome => colorant == "Gray";
    internal bool Process => colorant is "Cyan" or "Magenta" or "Yellow" or "Black";
    internal readonly HashSet<string> Named = new(StringComparer.Ordinal);
    internal VectorCanvas? Regions;
    internal readonly HashSet<string> Limitations = [];
    readonly Dictionary<Dict, Func<int,int,ushort>?> screens = [];
    readonly Dictionary<Dict, byte[]> curves = [];
    readonly record struct Key(Dict? Screen, Dict? Transfer, int X, int Y);
    readonly record struct Settings(Func<int,int,ushort>? Screen, byte[]? Curve, int X, int Y);
    readonly List<Settings> selectors = [default];
    readonly Dictionary<Key, int> keys = [];
    long bytes = 128L << 20;
    const int MaxSelectors = 65534;

    internal int Register(Dict? ht, object? transfer, (double X, double Y) origin, bool gray)
    {
        token.ThrowIfCancellationRequested();
        var component = ht == null ? null : PdfScreen.Component(file, ht, colorant);
        // Gray to native CMYK never passes through C, M or Y transfer.
        var fn = gray && colorant is "Cyan" or "Magenta" or "Yellow" ? null :
            PdfScreen.Transfer(file, ht, component, transfer, colorant);
        if (fn == null && component == null) return 0;
        var key = new Key(component, fn, PdfScreen.Origin(origin.X, dpi), PdfScreen.Origin(origin.Y, dpi));
        if (keys.TryGetValue(key, out int index)) return index;
        if (selectors.Count > MaxSelectors) throw new InvalidDataException("Too many device settings.");
        Func<int,int,ushort>? screen = null;
        if (component != null && !screens.TryGetValue(component, out screen))
        {
            int type = (int)file.Num(component.Get("HalftoneType"));
            long cost = type == 1 ? 2L << 20 : PdfScreen.Layout(file, component, type)?.Bytes ?? 0;
            if ((bytes -= cost*2) < 0 || screens.Count > 1024) throw new InvalidDataException("Screen memory limit.");
            screens[component] = screen = PdfScreen.Compile(file, component, dpi, token);
        }
        byte[]? table = null;
        if (fn != null && !curves.TryGetValue(fn, out table))
        {
            if (curves.Count >= 1024) throw new InvalidDataException("Transfer curve limit.");
            var compute = new PdfFunctions(file).Prepare(fn);
            table = new byte[256];
            for (int i = 0; i < table.Length; i++)
            {
                if (compute([i/255d]) is not [var mapped] || !double.IsFinite(mapped))
                    throw new InvalidDataException("Expected a single device transfer value.");
                table[i] = (byte)Math.Round(255*Math.Clamp(mapped, 0, 1));
            }
            curves.Add(fn, table);
        }
        keys.Add(key, selectors.Count);
        selectors.Add(new(screen, table, key.X, key.Y));
        return selectors.Count - 1;
    }

    internal int ScreenCount => screens.Values.Count(s=>s!=null);
    internal int TransferCount => curves.Count;

    internal void Transfer(Span<byte> ink, ReadOnlySpan<ushort> regions, byte[]? calibration)
    {
        for (int i = 0; i < ink.Length; i++)
        {
            if ((i & 65535) == 0) token.ThrowIfCancellationRequested();
            var index = regions[i];
            if (index >= selectors.Count) throw new InvalidDataException("Unknown reproduction region.");
            byte amount = ink[i];
            if (selectors[index].Curve is { } curve) amount = (byte)(255 - curve[255 - amount]);
            ink[i] = calibration == null ? amount : calibration[amount];
        }
    }

    internal byte[] Screen(ReadOnlySpan<byte> ink, ReadOnlySpan<ushort> regions, int width, ushort defaultThreshold, int levels)
    {
        var result = new byte[ink.Length];
        for (int i = 0; i < ink.Length; i++)
        {
            if ((i & 65535) == 0) token.ThrowIfCancellationRequested();
            var device = selectors[regions[i]];
            int threshold = device.Screen?.Invoke(i%width - device.X, i/width - device.Y) ?? defaultThreshold;
            int code = PdfScreen.Shade((255-ink[i])*257, threshold, levels);
            result[i] = (byte)(255 - (255*code + (levels-1)/2)/(levels-1));
        }
        return result;
    }

}
