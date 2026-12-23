using System.Buffers.Binary;
using System.Globalization;
using System.Numerics;

namespace FreeSlate.Xlsx.Model.Storage;

static partial class Segments
{
    /// <summary>How many rows a segment has at most, and from how many rows on Excel writes the repetition of a value as a run (measured: 63 stay packed).</summary>
    internal const int MostRows = 1 << 20;
    const int ShortestRun = 64;

    /// <summary>What the numbers of a column amount to, for the description of the column and of each segment.</summary>
    internal readonly record struct Statistics(int Rows, int Least, int Greatest, bool HasBlanks, int Runs, int Packed)
    {
        /// <summary>The statistics of nothing: the description has the number of a blank where there is no least one.</summary>
        public static readonly Statistics None = new(0, ColumnNumbers.Blank, ColumnNumbers.Blank, false, 0, 1);

        /// <summary>Whether all rows are blank.</summary>
        public bool OnlyBlanks => HasBlanks && Least == ColumnNumbers.Blank;

        public Statistics With(Statistics next)
        {
            if (Rows == 0)
                return next;
            // The least and the greatest are those of the values; blanks are told apart.
            var least = OnlyBlanks ? next.Least : next.OnlyBlanks ? Least : Math.Min(Least, next.Least);
            return new Statistics(Rows + next.Rows, least, Math.Max(Greatest, next.Greatest), HasBlanks || next.HasBlanks, Runs + next.Runs, Packed + next.Packed);
        }

        /// <summary>Adds what descriptions of a segment and of a column both say behind the number of distinct values.</summary>
        /// <param name="words">Whether it is a column with a dictionary of texts or bytes: only there Excel tells one without rows from one with values.</param>
        public StorageObject Describe(StorageObject of, bool words = false) => of
            .Int("MinDataID", Least).Int("MaxDataID", Greatest)
            .Int("OriginalMinSegmentDataID", OnlyBlanks || words && Rows == 0 ? int.MinValue : ColumnNumbers.Blank).Long("RLESortOrder", -1).Long("RowCount", Rows).Put("HasNulls", HasBlanks)
            .Long("RLERuns", Runs).Long("OthersRLERuns", Packed);

        /// <summary>The statistics of a segment.</summary>
        public StorageObject Describe() => Describe(new StorageObject("XMColumnSegmentStats").Long("DistinctStates", 0));
    }

    /// <summary>What descriptions say where nobody counted.</summary>
    internal static readonly Statistics Untold = Statistics.None with { Packed = 0 };

    /// <summary>
    /// Writes the numbers of a column's values: the file, what the table's description says of each segment, and the statistics of all.
    /// </summary>
    /// <param name="ids">For each row the number of its value; 2 for a blank, the values from 3 on.</param>
    /// <param name="mask">What Excel writes as Mask: 1 in tables of queries, 0 in those of sheets.</param>
    public static (byte[] File, List<StorageObject> Descriptions, Statistics Statistics) Write(ReadOnlySpan<int> ids, int mask)
    {
        using var file = new MemoryStream(ids.Length / 4 + 256);
        var descriptions = new List<StorageObject>();
        var all = Statistics.None;
        // A table without rows has a segment without rows.
        do
        {
            var segment = ids[..Math.Min(ids.Length, MostRows)];
            ids = ids[segment.Length..];
            var (statistics, least, width, entries, packed) = WriteSegment(file, segment);
            descriptions.Add(Describe(statistics, $"XMRENoSplitCompressionInfo<{width}>", least, entries, packed, mask));
            all = all.With(statistics);
        }
        while (!ids.IsEmpty);
        return (file.ToArray(), descriptions, all);
    }

    /// <summary>The column that numbers the rows of a table: a segment is one run of numbers that count up.</summary>
    public static (byte[] File, List<StorageObject> Descriptions, Statistics Statistics) WriteRowNumbers(int rows)
    {
        using var file = new MemoryStream();
        var descriptions = new List<StorageObject>();
        var all = Untold;
        var first = ColumnNumbers.First;
        do
        {
            var count = Math.Min(rows, MostRows);
            rows -= count;
            WritePart(file, [(-1, count)], 16);
            WritePart(file, [], 0);
            var statistics = count == 0 ? all : new Statistics(count, first, first + count - 1, false, 0, 0);
            descriptions.Add(Describe(statistics, "XM123CompressionInfo", first, -1, count, 0));
            all = all.With(statistics);
            first += count;
        }
        while (rows > 0);
        return (file.ToArray(), descriptions, all);
    }

    /// <summary>
    /// Writes numbers packed alike, without runs: how the orders of values, relationships and hierarchies are kept. The file is one part of so many
    /// numbers of 32 bits or fewer.
    /// </summary>
    public static void WritePlain(Stream file, ReadOnlySpan<int> numbers, int least, int width)
    {
        var words = new ulong[numbers.Length / (64 / width) + 1];
        Pack(numbers, least, width, words, 0);
        WritePart(file, words);
    }

    /// <summary>The fewest bits numbers from 0 to a greatest one can be packed into.</summary>
    public static int WidthFor(uint greatest)
    {
        var bits = Math.Max(1, 32 - BitOperations.LeadingZeroCount(greatest));
        foreach (var width in Widths)
        {
            if (width >= bits)
                return width;
        }
        return 32;
    }

    /// <summary>
    /// Writes a segment: a list of runs and pieces, each a value with its number of rows or the place from which on so many rows stand packed
    /// (-1 is the first), then all packed ones.
    /// </summary>
    static (Statistics Statistics, int Least, int Width, int Entries, int Packed) WriteSegment(Stream file, ReadOnlySpan<int> ids)
    {
        int least = int.MaxValue, greatest = ColumnNumbers.Blank;
        var blanks = false;
        foreach (var id in ids)
        {
            if (id == ColumnNumbers.Blank)
                blanks = true;
            else
            {
                least = Math.Min(least, id);
                greatest = Math.Max(greatest, id);
            }
        }
        if (least == int.MaxValue)
            least = ColumnNumbers.Blank;
        // The packed numbers begin with the least of the segment: that of the blank, where there is one.
        var from = blanks ? ColumnNumbers.Blank : least;
        var width = WidthFor((uint)(greatest - from));

        var entries = new List<(int Value, int Count)>();
        var words = new ulong[ids.Length / (64 / width) + 1];
        int packed = 0, runs = 0, pieces = 0, start = 0;
        for (var row = 0; row < ids.Length;)
        {
            var end = row + 1;
            while (end < ids.Length && ids[end] == ids[row])
                end++;
            if (end - row >= ShortestRun)
            {
                Piece(row, ids);
                entries.Add((ids[row], end - row));
                runs++;
                start = end;
            }
            row = end;
        }
        Piece(ids.Length, ids);

        void Piece(int end, ReadOnlySpan<int> ids)
        {
            if (end == start)
                return;
            entries.Add((-1 - packed, end - start));
            Pack(ids[start..end], from, width, words, packed);
            packed += end - start;
            pieces++;
        }

        WritePart(file, entries, Allocated(entries.Count) / 2);
        WritePart(file, words.AsSpan(0, packed / (64 / width) + 1));
        // Excel counts a piece for a segment without rows too.
        return (new Statistics(ids.Length, least, greatest, blanks, runs, ids.IsEmpty ? 1 : pieces), from, width, entries.Count, packed);
    }

    static void Pack(ReadOnlySpan<int> numbers, int least, int width, Span<ulong> words, int place)
    {
        var perWord = 64 / width;
        foreach (var number in numbers)
        {
            words[place / perWord] |= (ulong)(uint)(number - least) << place % perWord * width;
            place++;
        }
    }

    /// <summary>For how many numbers of 32 bits Excel makes room for a list of runs, two for each and two behind the last: a power of two from 32 on.</summary>
    static int Allocated(int entries) => (int)BitOperations.RoundUpToPowerOf2((uint)Math.Max(32, Used(entries)));

    static int Used(int entries) => 2 * (entries + 1);

    static void WritePart(Stream file, ReadOnlySpan<ulong> words)
    {
        Span<byte> bytes = stackalloc byte[8];
        BinaryPrimitives.WriteUInt64LittleEndian(bytes, (ulong)words.Length);
        file.Write(bytes);
        foreach (var word in words)
        {
            BinaryPrimitives.WriteUInt64LittleEndian(bytes, word);
            file.Write(bytes);
        }
    }

    static void WritePart(Stream file, List<(int Value, int Count)> entries, int size)
    {
        var words = new ulong[size];
        for (var i = 0; i < entries.Count; i++)
            words[i] = (uint)entries[i].Value | (ulong)(uint)entries[i].Count << 32;
        WritePart(file, words);
    }

    /// <summary>What a table's description says of a segment.</summary>
    /// <param name="packing">The class that packs its numbers.</param>
    /// <param name="least">The least of the packed numbers.</param>
    /// <param name="entries">How many runs and pieces it has; -1 for row numbers, whose one piece Excel does not count.</param>
    /// <param name="packed">How many numbers are packed.</param>
    static StorageObject Describe(Statistics statistics, string packing, int least, int entries, int packed, int mask)
    {
        var inner = new StorageObject("XMColumnSegment").Long("Records", packed).Long("Mask", 0)
            .Add("CompressionInfo", new StorageObject(packing).Int("Min", least))
            .Add("ColumnSegmentStats", Untold.Describe());
        // Between two marks in the list of runs lie a 64th of the rows, as far as a power of two gives it (measured with 1 to a million of rows).
        var marks = entries < 0 ? 24 : statistics.Rows < 64 ? 1 : BitOperations.Log2((uint)statistics.Rows) - 6;
        return new StorageObject("XMColumnSegment").Long("Records", statistics.Rows).Long("Mask", mask)
            .Add("SubSegment", inner)
            .Add("CompressionInfo", new StorageObject($"XMHybridRLECompressionInfo<class {packing}>")
                .Add("RLECompression", new StorageObject("XMRLECompressionInfo").Long("BookmarkBits", marks).Long("StorageAllocSize", Allocated(entries))
                    .Long("StorageUsedSize", Used(Math.Max(0, entries))).Put("SegmentNeedsResizing", false))
                .Add("SubCompression", new StorageObject(packing).Int("Min", least)))
            .Add("ColumnSegmentStats", statistics.Describe());
    }

    /// <summary>What a table's description says of a segment whose numbers are packed alike, without runs; of its statistics nothing is kept.</summary>
    public static StorageObject DescribePlain(int records, int least, int width) =>
        new StorageObject("XMColumnSegment").Long("Records", records).Long("Mask", 0)
            .Add("CompressionInfo", new StorageObject(string.Create(CultureInfo.InvariantCulture, $"XMRENoSplitCompressionInfo<{width}>")).Int("Min", least))
            .Add("ColumnSegmentStats", Untold.Describe());
}
