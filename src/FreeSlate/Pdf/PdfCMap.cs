using System.Buffers.Binary;
using System.IO.Compression;

namespace FreeSlate.Pdf;

/// <summary>
/// ISO 32000-1 Table 118 and 32000-2 Table 116. Built by tools/PdfCheck/generate_cmaps.py from Adobe's published
/// character collection data. Only used maps are inflated, once across documents.
/// </summary>
sealed class PdfCMap
{
    static readonly Dictionary<string, Lazy<PdfCMap>> encodings = [];
    static readonly Dictionary<string, Lazy<string[]>> collections = [];
    readonly record struct Range(byte Size, uint Start, uint End, ushort FirstCid);
    readonly Range[] ranges;
    readonly PdfCMap? parent;
    public readonly string Ordering;
    public readonly (int Size, int First, int Last)[] CodeSpaces;

    static PdfCMap()
    {
        using var resource = typeof(PdfCMap).Assembly.GetManifestResourceStream("PdfCMaps.bin")!;
        using var reader = new BinaryReader(resource);
        while (resource.Position < resource.Length)
        {
            string key = reader.ReadString();
            byte[] data = reader.ReadBytes(reader.ReadInt32());
            if (key.StartsWith("Adobe-", StringComparison.Ordinal))
                collections.Add(key[6..^5], new(() => ReadCollection(data)));
            else encodings.Add(key, new(() => new PdfCMap(data)));
        }
    }

    static BinaryReader Open(byte[] data) => new(new ZLibStream(new MemoryStream(data), CompressionMode.Decompress));

    static string[] ReadCollection(byte[] data)
    {
        using var reader = Open(data);
        var text = new string[reader.ReadInt32()];
        for (int i = 0; i < text.Length; i++) text[i] = reader.ReadString();
        return text;
    }

    PdfCMap(byte[] data)
    {
        using var reader = Open(data);
        Ordering = reader.ReadString();
        parent = Find(reader.ReadString());
        int count = reader.ReadByte();
        CodeSpaces = count == 0 && parent != null ? parent.CodeSpaces : new (int, int, int)[count];
        for (int i = 0; i < count; i++) CodeSpaces[i] = (reader.ReadByte(), reader.ReadInt32(), reader.ReadInt32());
        ranges = new Range[reader.ReadInt32()];
        for (int i = 0; i < ranges.Length; i++)
            ranges[i] = new(reader.ReadByte(), reader.ReadUInt32(), reader.ReadUInt32(), reader.ReadUInt16());
    }

    public static PdfCMap? Find(string name) => encodings.GetValueOrDefault(name)?.Value;

    public static string[]? Unicode(string ordering) => collections.GetValueOrDefault(ordering)?.Value;

    // Inspect the actual code units before the tolerant decoder substitutes
    // replacement characters. A literal U+FFFD is a valid target.
    internal static bool ValidUnicode(ReadOnlySpan<byte> bytes)
    {
        if ((bytes.Length & 1) != 0) return false;
        bool needLow = false;
        for (int i = 0; i < bytes.Length; i += 2)
        {
            char unit = (char)BinaryPrimitives.ReadUInt16BigEndian(bytes[i..]);
            if (needLow != char.IsLowSurrogate(unit)) return false;
            needLow = char.IsHighSurrogate(unit);
        }
        return !needLow;
    }

    // The high bit of the internal size field distinguishes a constant
    // notdef from an incrementing character range. A child can replace
    // either one, without changing precedence between the two kinds.
    public int? Cid(int size, uint code, bool fallback = false)
    {
        if (fallback) size |= 128;
        int lo = 0, hi = ranges.Length - 1;
        while (lo <= hi)
        {
            int mid = (lo + hi) / 2;
            var range = ranges[mid];
            if (range.Size > size || range.Size == size && range.Start > code) hi = mid - 1;
            else if (range.Size < size || range.End < code) lo = mid + 1;
            else return range.FirstCid + (fallback ? 0 : (int)(code - range.Start));
        }
        return parent?.Cid(size & 127, code, fallback);
    }
}
