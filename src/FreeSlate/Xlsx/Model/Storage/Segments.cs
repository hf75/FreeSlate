using System.Buffers.Binary;
using System.Globalization;
using System.Runtime.InteropServices;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// The files *.idf ([MS-XLDM] 2.3.1.1, 2.7): for each row of a table the number of its value (its data id) in a column's dictionary, in
/// segments of up to some million rows. A segment lists runs of a value and, between them, how many values stand packed into as few bits as their
/// range needs, in a second part behind it.
/// </summary>
static partial class Segments
{
    /// <summary>
    /// The numbers of bits values are packed into; as many as fit whole stand in each 64 bits, from the lowest on.
    /// </summary>
    static ReadOnlySpan<byte> Widths => [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 16, 21, 32];

    /// <summary>How many rows the segments have together.</summary>
    /// <exception cref="InvalidDataException">They are more than a column can have.</exception>
    public static int Rows(IReadOnlyList<StorageObject> segments)
    {
        long rows = 0;
        foreach (var segment in segments)
        {
            var records = segment.Number("Records");
            if (records < 0 || (rows += records) > Array.MaxLength)
                throw new InvalidDataException("A column of the data model has more rows than there can be.");
        }
        return (int)rows;
    }

    /// <summary>Reads the numbers of a column's values, one for each row.</summary>
    /// <exception cref="InvalidDataException">The file is damaged, or its segments are not as described.</exception>
    public static int[] Read(ReadOnlySpan<byte> file, IReadOnlyList<StorageObject> segments)
    {
        // What the runs of a segment add up to is checked before room is made: a file of some bytes cannot ask for gigabytes by its description alone.
        var rows = Rows(segments);
        long given = 0;
        var rest = file;
        foreach (var segment in segments)
            given += Parts(ref rest, segment).Count(segment.Number("Records"));
        if (given != rows)
            throw Damaged();

        var ids = new int[rows];
        var to = ids.AsSpan();
        rest = file;
        foreach (var segment in segments)
        {
            var parts = Parts(ref rest, segment);
            var records = (int)segment.Number("Records");
            parts.Read(to[..records]);
            to = to[records..];
        }
        return ids;
    }

    /// <summary>Finds the parts of the next segment and how its values are packed.</summary>
    static Coded Parts(ref ReadOnlySpan<byte> rest, StorageObject segment)
    {
        var first = Part(ref rest);
        var packing = segment.Member("CompressionInfo") ?? throw Damaged();
        const string hybrid = "XMHybridRLECompressionInfo<class ", packed = "XMRENoSplitCompressionInfo<";
        if (packing.Type.StartsWith(hybrid, StringComparison.Ordinal))
        {
            var second = Part(ref rest);
            var inner = packing.Member("SubCompression") ?? segment.Member("SubSegment")?.Member("CompressionInfo") ?? throw Damaged();
            var name = packing.Type.AsSpan(hybrid.Length);
            return new Coded(true, first, second, name.StartsWith("XM123CompressionInfo", StringComparison.Ordinal) ? 0 : Width(name), Least(inner));
        }
        if (packing.Type.StartsWith(packed, StringComparison.Ordinal))
            return new Coded(false, [], first, Width(packing.Type), Least(packing));
        throw new InvalidDataException($"The data model packs a column in a way unknown to this engine ({packing.Type}).");

        static int Least(StorageObject packing) => (int)Math.Clamp(packing.Number("Min", 0), int.MinValue, int.MaxValue);

        static int Width(ReadOnlySpan<char> name)
        {
            name = name[(name.IndexOf('<') + 1)..];
            return name.IndexOf('>') is > 0 and var end && int.TryParse(name[..end], NumberStyles.None, CultureInfo.InvariantCulture, out var width) && Widths.Contains((byte)Math.Min(width, 255)) ? width : throw Damaged();
        }
    }

    /// <summary>The next part of the file: how many eight bytes it has, and these.</summary>
    static ReadOnlySpan<byte> Part(ref ReadOnlySpan<byte> rest)
    {
        if (rest.Length < 8)
            throw Damaged();
        var size = BinaryPrimitives.ReadUInt64LittleEndian(rest);
        if (size > (ulong)(rest.Length - 8) / 8)
            throw Damaged();
        var part = rest.Slice(8, (int)size * 8);
        rest = rest[(8 + part.Length)..];
        return part;
    }

    /// <summary>A segment as it stands in the file: runs (none where all values are packed alike), packed values, how many bits each has (0 for row numbers) and the least of them.</summary>
    readonly ref struct Coded(bool hasRuns, ReadOnlySpan<byte> runs, ReadOnlySpan<byte> packed, int width, int least)
    {
        readonly ReadOnlySpan<byte> runs = runs, packed = packed;

        /// <summary>How many rows the segment gives, up to the number it is said to have.</summary>
        public long Count(long records)
        {
            if (!hasRuns)
                return Math.Min(records, packed.Length / 8L * (64 / width));
            long rows = 0;
            for (var rest = runs; rows < records && rest.Length >= 8; rest = rest[8..])
            {
                var count = BinaryPrimitives.ReadInt32LittleEndian(rest[4..]);
                if (count < 0)
                    throw Damaged();
                rows += count;
            }
            return Math.Min(rows, records);
        }

        public void Read(Span<int> to)
        {
            if (!hasRuns)
            {
                Unpack(0, to);
                return;
            }
            for (var rest = runs; !to.IsEmpty; rest = rest[8..])
            {
                if (rest.Length < 8)
                    throw Damaged();
                int value = BinaryPrimitives.ReadInt32LittleEndian(rest), count = BinaryPrimitives.ReadInt32LittleEndian(rest[4..]);
                if (count < 0 || count > to.Length)
                    throw Damaged();
                // A value is a run of itself; a negative one says from where on so many stand packed (-1 is the first).
                if (value >= 0)
                    to[..count].Fill(value);
                else if (width > 0)
                    Unpack(-1L - value, to[..count]);
                else
                {
                    for (var row = 0; row < count; row++)
                        to[row] = unchecked(least + row);
                }
                to = to[count..];
            }
        }

        void Unpack(long from, Span<int> to)
        {
            var words = MemoryMarshal.Cast<byte, ulong>(packed);
            var perWord = 64 / width;
            if (from + to.Length > (long)words.Length * perWord)
                throw Damaged();
            var mask = ulong.MaxValue >> (64 - width);
            var at = (int)(from / perWord);
            var place = (int)(from % perWord);
            for (var row = 0; row < to.Length; at++, place = 0)
            {
                var word = (BitConverter.IsLittleEndian ? words[at] : BinaryPrimitives.ReverseEndianness(words[at])) >> place * width;
                for (; place < perWord && row < to.Length; place++, word >>= width)
                    to[row++] = unchecked(least + (int)(word & mask));
            }
        }
    }

    static InvalidDataException Damaged() => new("A column of the data model is damaged: its segments are not as described.");
}
