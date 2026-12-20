using System.Collections.Concurrent;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using FreeSlate.Fonts;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>
/// Measures texts as Windows draws them on the screen, which is what Excel fits a cell's text to its column with. The
/// checks can use it in place of the engine's own measurer (--gdi): what then still differs from Excel is not the
/// fonts' widths. Works on a device context in memory; nothing is shown.
/// </summary>
[SupportedOSPlatform("windows")]
public sealed class GdiMeasurer : TextMeasurer, IDisposable
{
    readonly nint context = CreateCompatibleDC(0);
    readonly object gate = new();
    readonly ConcurrentDictionary<(string Family, int Kind, int Pixels, bool Bold, bool Italic), FontWidths> fonts = new();
    readonly HashSet<string> loaded = new(StringComparer.OrdinalIgnoreCase);

    public override FontWidths Font(string family, double size, bool bold, bool italic) => Font(family, 0, size, bold, italic);

    /// <summary>The kind of family goes to Windows with the name, as Excel passes it: it chooses the font that stands in for one that is not installed.</summary>
    public override FontWidths Font(string family, int kind, double size, bool bold, bool italic) =>
        fonts.GetOrAdd((family.ToLowerInvariant(), kind is >= 1 and <= 5 ? kind : 0, PixelsPerEm(size), bold, italic), key => new Widths(this, family, key.Kind, key.Pixels, bold, italic));

    /// <summary>Makes a font of Office's own store known to this process, as Office does for itself: the system does not list those.</summary>
    void Load(string family)
    {
        if (!loaded.Add(family))
            return;
        foreach (var face in FontLocator.Default.Faces(family))
        {
            if (!face.System && File.Exists(face.Path))
                AddFontResourceExW(face.Path, Private, 0);
        }
    }

    public void Dispose()
    {
        lock (gate)
            DeleteDC(context);
    }

    sealed class Widths : FontWidths
    {
        readonly GdiMeasurer owner;
        readonly nint font;
        readonly int[] basic = new int[256];
        readonly ConcurrentDictionary<int, int> others = new();
        readonly int overhang, ascent;

        public override int Overhang => overhang;

        public override int Ascent => ascent;

        public override bool Slanted { get; }

        public Widths(GdiMeasurer owner, string family, int kind, int pixels, bool bold, bool italic)
        {
            this.owner = owner;
            Slanted = italic;
            lock (owner.gate)
            {
                owner.Load(family);
                font = CreateFontW(-pixels, 0, 0, 0, bold ? 700 : 400, italic ? 1u : 0, 0, 0, 1, 0, 0, 0, (uint)(kind << 4), family);
                var before = SelectObject(owner.context, font);
                GetCharWidth32W(owner.context, 0, 255, basic);
                // The ninth number of the font's metrics is what a text is wider than its characters (tmOverhang), the
                // second its height above the baseline (tmAscent).
                var metrics = new int[32];
                if (GetTextMetricsW(owner.context, metrics))
                    (overhang, ascent) = (metrics[8], metrics[1]);
                SelectObject(owner.context, before);
            }
        }

        public override int Width(int character) => (uint)character < 256 ? basic[character] : others.GetOrAdd(character, Measure);

        int Measure(int character)
        {
            lock (owner.gate)
            {
                var before = SelectObject(owner.context, font);
                try
                {
                    var text = char.ConvertFromUtf32(character);
                    return GetTextExtentPoint32W(owner.context, text, text.Length, out var size) ? size.Width : 0;
                }
                finally
                {
                    SelectObject(owner.context, before);
                }
            }
        }
    }

    const uint Private = 0x10;

    [StructLayout(LayoutKind.Sequential)]
    struct Size
    {
        public int Width, Height;
    }

    [DllImport("gdi32.dll")]
    static extern nint CreateCompatibleDC(nint context);

    [DllImport("gdi32.dll")]
    static extern bool DeleteDC(nint context);

    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
    static extern nint CreateFontW(int height, int width, int escapement, int orientation, int weight, uint italic, uint underline, uint strikeOut,
        uint charSet, uint outPrecision, uint clipPrecision, uint quality, uint pitchAndFamily, string faceName);

    [DllImport("gdi32.dll")]
    static extern nint SelectObject(nint context, nint handle);

    [DllImport("gdi32.dll")]
    static extern bool GetCharWidth32W(nint context, uint first, uint last, [Out] int[] widths);

    [DllImport("gdi32.dll")]
    static extern bool GetTextMetricsW(nint context, [Out] int[] metrics);

    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
    static extern bool GetTextExtentPoint32W(nint context, string text, int count, out Size size);

    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
    static extern int AddFontResourceExW(string path, uint flags, nint reserved);
}
