using System.Buffers.Binary;
using FreeSlate.Html;

namespace FreeSlate.Vba;

/// <summary>A picture programs hand around (StdPicture): what LoadPicture reads from a file and a control or a chart shows.</summary>
public sealed class VbaPicture : VbaObject
{
    internal static readonly VbaType Described = VbaType.Of<VbaPicture>("Picture", t =>
    {
        t.Get("Handle As Long", o => o.Kind == 0 ? 0 : o.GetHashCode() | 1);
        t.Property("hPal As Long", _ => 0, (_, _) => { });
        t.Get("Type As Integer", o => VbaValue.Integer((short)o.Kind));
        t.Get("Width As Long", o => o.Width);
        t.Get("Height As Long", o => o.Height);
        t.Method("Render(hdc As Long, x As Long, y As Long, cx As Long, cy As Long, xSrc As Long, ySrc As Long, cxSrc As Long, cySrc As Long, prcWBounds)", (_, _) => throw VbaErrors.Raise(VbaErrors.NoSuchAction));
        t.Hide("Render");
        t.Default("Handle");
        t.Create(() => new VbaPicture([]));
    });

    readonly byte[] data;

    /// <summary>A picture from the bytes of its file: PNG, JPEG, GIF, BMP, a metafile; an empty one from none.</summary>
    public VbaPicture(byte[] data)
    {
        ArgumentNullException.ThrowIfNull(data);
        this.data = data;
        if (data.Length == 0)
            return;
        var isMetafile = data.Length > 44 && (data.AsSpan(0, 4).SequenceEqual((ReadOnlySpan<byte>)[0xD7, 0xCD, 0xC6, 0x9A]) || data.AsSpan(40, 4).SequenceEqual(" EMF"u8));
        var (width, height) = isMetafile ? SizeOfMetafile(data) : ImageInfo.Size(data);
        if (width <= 0 || height <= 0)
            return;
        // Pictures without a size of their own have 96 dots per inch.
        (Kind, Width, Height) = (isMetafile ? 2 : 1, (int)Math.Round(Math.Min(width, 1e6) * 2540 / 96), (int)Math.Round(Math.Min(height, 1e6) * 2540 / 96));
    }

    /// <summary>The size a metafile names for itself, in pixels: an enhanced one in hundredths of a millimeter, a placeable one in units of its own per inch.</summary>
    static (double Width, double Height) SizeOfMetafile(byte[] data)
    {
        if (data[0] != 0xD7)
            return ((BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(32)) - (double)BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(24))) * 96 / 2540,
                (BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(36)) - (double)BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(28))) * 96 / 2540);
        double units = Math.Max(1, (int)BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(14)));
        return (Math.Abs(At(10) - At(6)) * 96 / units, Math.Abs(At(12) - At(8)) * 96 / units);

        int At(int offset) => BinaryPrimitives.ReadInt16LittleEndian(data.AsSpan(offset));
    }

    public override VbaType Type => Described;

    /// <summary>The bytes of the picture's file.</summary>
    public ReadOnlyMemory<byte> Data => data;

    /// <summary>0 for no picture, 1 for one of dots, 2 for a metafile, 3 for an icon.</summary>
    internal int Kind { get; }

    /// <summary>The size in hundredths of a millimeter.</summary>
    public int Width { get; }

    public int Height { get; }
}
