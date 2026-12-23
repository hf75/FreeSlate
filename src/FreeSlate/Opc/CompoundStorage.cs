using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Opc;

/// <summary>
/// What a compound file ([MS-CFB]) holds as the tree it is: a storage with the storages and streams in it, its class and its
/// times. <see cref="CompoundFile"/> finds streams by their names alone and gives what a damaged file still has; this reads a
/// file whole or not at all, for what is written back (projects of macros, embedded objects).
/// </summary>
sealed class CompoundStorage(string name = CompoundStorage.RootName)
{
    public const string RootName = "Root Entry";

    /// <summary>How deep storages may lie in each other: dialogs hold a storage for every frame inside a frame.</summary>
    const int Deepest = 100;

    readonly List<CompoundStorage> storages = [];
    readonly List<(string Name, byte[] Data)> streams = [];

    public string Name { get; } = name;

    /// <summary>The class of the object the storage keeps; none in most.</summary>
    public Guid ClassId { get; set; }

    /// <summary>Bits that belong to the program that wrote it.</summary>
    public uint State { get; set; }

    /// <summary>When it was made and changed, as the file counts time (units of 100 nanoseconds since 1601); 0 where it does not say.</summary>
    public ulong Created { get; set; }

    public ulong Modified { get; set; }

    public IReadOnlyList<CompoundStorage> Storages => storages;

    public IReadOnlyList<(string Name, byte[] Data)> Streams => streams;

    /// <summary>The storage of a name in this one; capitals do not count, as everywhere in the format.</summary>
    public CompoundStorage? Storage(string name) => storages.Find(s => Same(s.Name, name));

    /// <summary>The bytes of the stream of a name in this storage.</summary>
    public byte[]? Stream(string name) => streams.Find(s => Same(s.Name, name)).Data;

    /// <summary>Adds a storage, instead of one of the same name.</summary>
    public CompoundStorage Add(CompoundStorage storage)
    {
        Remove(storage.Name);
        storages.Add(Valid(storage));
        return storage;
    }

    /// <summary>Adds a stream or gives one other bytes.</summary>
    public void Set(string name, byte[] data)
    {
        var at = streams.FindIndex(s => Same(s.Name, name));
        if (at >= 0)
            streams[at] = (streams[at].Name, data);
        else
            streams.Add((Valid(name), data));
    }

    /// <summary>Takes a storage or stream out; whether there was one.</summary>
    public bool Remove(string name) => storages.RemoveAll(s => Same(s.Name, name)) + streams.RemoveAll(s => Same(s.Name, name)) > 0;

    /// <summary>The storages and streams in the order of the format's tree: shorter names first, then by capital letters.</summary>
    public IEnumerable<(string Name, byte[]? Data, CompoundStorage? Storage)> Entries =>
        streams.Select(s => (s.Name, Data: (byte[]?)s.Data, Storage: (CompoundStorage?)null)).Concat(storages.Select(s => (s.Name, Data: (byte[]?)null, Storage: (CompoundStorage?)s)))
            .OrderBy(e => e.Name, Order);

    /// <summary>The order of names in a storage.</summary>
    public static readonly Comparer<string> Order = Comparer<string>.Create((a, b) =>
        a.Length != b.Length ? a.Length.CompareTo(b.Length) : string.CompareOrdinal(a.ToUpperInvariant(), b.ToUpperInvariant()));

    /// <summary>The same storage under another name; the streams are shared.</summary>
    public CompoundStorage As(string name)
    {
        var copy = new CompoundStorage(name) { ClassId = ClassId, State = State, Created = Created, Modified = Modified };
        copy.streams.AddRange(streams);
        copy.storages.AddRange(storages.Select(s => s.As(s.Name)));
        return copy;
    }

    /// <summary>Whether another storage holds the same, but for the times.</summary>
    public bool Same(CompoundStorage other)
    {
        if (ReferenceEquals(this, other))
            return true;
        if (ClassId != other.ClassId || State != other.State || streams.Count != other.streams.Count || storages.Count != other.storages.Count)
            return false;
        return Entries.Zip(other.Entries).All(p => Same(p.First.Name, p.Second.Name)
            && (p.First.Storage is { } storage ? p.Second.Storage is { } others && storage.Same(others) : p.Second.Data is { } data && p.First.Data.AsSpan().SequenceEqual(data)));
    }

    static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    static CompoundStorage Valid(CompoundStorage storage)
    {
        Valid(storage.Name);
        return storage;
    }

    static string Valid(string name) =>
        name.Length is 0 or > 31 || name.AsSpan().IndexOfAny("/\\:!") >= 0 ? throw new ArgumentException($"A compound file cannot hold the name {name}.") : name;

    /// <summary>The file, with this storage as its root.</summary>
    public byte[] ToArray() => CompoundFileWriter.Write(this);

    /// <summary>Reads a compound file.</summary>
    /// <exception cref="InvalidDataException">It is none, or damaged: cut short, with chains of sectors or a tree that run in circles or lead out of the file.</exception>
    public static CompoundStorage Read(byte[] file) => new Reader(file).Root();

    static InvalidDataException Damaged(string what) => new($"The compound file is damaged: {what}.");

    sealed class Reader
    {
        const uint LastRegular = 0xFFFFFFFA, None = 0xFFFFFFFF;

        readonly byte[] file;
        readonly int sector, sectors;
        readonly bool wide;
        readonly uint[] table, miniTable;
        readonly byte[] directory, mini;
        readonly bool[] seen;
        long left;

        public Reader(byte[] file)
        {
            if (!CompoundFile.IsCompoundFile(file))
                throw new InvalidDataException("Not a compound file.");
            this.file = file;
            sector = Word(file, 0x1E) switch { 9 => 512, 12 => 4096, var other => throw Damaged($"sectors of 2^{other} bytes") };
            if (Word(file, 0x20) != 6 || Long(file, 0x38) != 4096)
                throw Damaged("small streams in sectors the format does not know");
            wide = sector == 4096;
            // The header fills the first sector; the last one may be cut short where the file ends with a stream.
            sectors = (file.Length - 1) / sector;
            left = file.Length;

            // Where the table of sectors lies: 109 of its sectors are named in the header, more in a chain of their own.
            var places = new List<uint>();
            for (var i = 0; i < 109; i++)
                Add(Long(file, 0x4C + 4 * i));
            var next = Long(file, 0x44);
            for (var count = 0; next <= LastRegular; count++)
            {
                if (count > sectors)
                    throw Damaged("the list of its table runs in a circle");
                var at = Whole(next);
                for (var i = 0; i < sector - 4; i += 4)
                    Add(Long(file, at + i));
                next = Long(file, at + sector - 4);
            }
            table = Numbers(places);
            void Add(uint place)
            {
                if (place > LastRegular)
                    return;
                if (places.Count >= sectors)
                    throw Damaged("its table is larger than the file");
                places.Add(place);
            }

            directory = Chain(Long(file, 0x30), -1);
            miniTable = Numbers(Places(Long(file, 0x3C)));
            if (directory.Length < 128 || directory[0x42] != 5)
                throw Damaged("it has no root");
            seen = new bool[directory.Length / 128];
            mini = Chain(Long(directory, 0x74), Size(0));
        }

        public CompoundStorage Root() => Storage(0, new CompoundStorage(), 0);

        CompoundStorage Storage(uint id, CompoundStorage storage, int depth)
        {
            if (depth > Deepest)
                throw Damaged("storages lie too deep in each other");
            var at = (int)id * 128;
            storage.ClassId = new Guid(directory.AsSpan(at + 0x50, 16));
            (storage.State, storage.Created, storage.Modified) = (Long(directory, at + 0x60), Double(directory, at + 0x64), Double(directory, at + 0x6C));
            seen[id] = true;

            // The entries are a tree by their names, walked from left to right without recursion: a damaged one may be a long list.
            var waiting = new Stack<uint>();
            var next = Long(directory, at + 0x4C);
            while (next != None || waiting.Count > 0)
            {
                while (next != None)
                {
                    if (next >= seen.Length || seen[next])
                        throw Damaged("the tree of its names runs in a circle or out of the file");
                    seen[next] = true;
                    waiting.Push(next);
                    next = Long(directory, (int)next * 128 + 0x44);
                }
                var entry = waiting.Pop();
                var place = (int)entry * 128;
                var name = Name(place);
                switch (directory[place + 0x42])
                {
                    case 1:
                        storage.storages.Add(Storage(entry, new CompoundStorage(name), depth + 1));
                        break;
                    case 2:
                        storage.streams.Add((name, Stream(Long(directory, place + 0x74), Size(place))));
                        break;
                    default:
                        throw Damaged("something in it is neither a storage nor a stream");
                }
                next = Long(directory, place + 0x48);
            }
            return storage;
        }

        string Name(int place)
        {
            var length = Word(directory, place + 0x40);
            if (length > 64)
                throw Damaged("a name is too long");
            return Encoding.Unicode.GetString(directory, place, Math.Max(length - 2, 0) & ~1);
        }

        /// <summary>The size of a stream; files with small sectors leave the upper half of the number undefined.</summary>
        long Size(int place) => wide ? (long)Math.Min(Double(directory, place + 0x78), long.MaxValue) : Long(directory, place + 0x78);

        byte[] Stream(uint start, long size)
        {
            // Every sector belongs to one stream: together they are not larger than the file.
            if (size > left)
                throw Damaged("its streams are larger than the file");
            left -= size;
            if (size >= 4096)
                return Chain(start, size);
            var data = new byte[size];
            for (var done = 0; done < size; done += 64)
            {
                var count = (int)Math.Min(64, size - done);
                if (start >= miniTable.Length || start * 64L + count > mini.Length)
                    throw Damaged("a small stream leads out of the file");
                mini.AsSpan((int)start * 64, count).CopyTo(data.AsSpan(done));
                start = miniTable[start];
            }
            return data;
        }

        /// <summary>The bytes of a chain of sectors, as many as it should have or all (-1).</summary>
        byte[] Chain(uint start, long size)
        {
            if (size > file.Length)
                throw Damaged("a stream is larger than the file");
            var places = Places(start, size < 0 ? -1 : (int)((size + sector - 1) / sector));
            var data = new byte[size < 0 ? (long)places.Count * sector : size];
            for (var i = 0; i < places.Count; i++)
            {
                var at = (places[i] + 1L) * sector;
                var count = (int)Math.Min(sector, data.Length - (long)i * sector);
                if (at + count > file.Length)
                    throw Damaged("it ends too early");
                file.AsSpan((int)at, count).CopyTo(data.AsSpan(i * sector));
            }
            return data;
        }

        /// <summary>The sectors of a chain, a number of them or all.</summary>
        List<uint> Places(uint start, int count = -1)
        {
            var places = new List<uint>();
            for (var next = start; count < 0 ? next <= LastRegular : places.Count < count; next = table[next])
            {
                if (places.Count >= sectors || next >= table.Length)
                    throw Damaged("a chain of sectors runs in a circle or out of the file");
                places.Add(next);
            }
            return places;
        }

        uint[] Numbers(List<uint> places)
        {
            var numbers = new uint[places.Count * (sector / 4)];
            for (var i = 0; i < places.Count; i++)
            {
                var at = Whole(places[i]);
                for (var k = 0; k < sector / 4; k++)
                    numbers[i * (sector / 4) + k] = Long(file, at + 4 * k);
            }
            return numbers;
        }

        /// <summary>Where a sector begins that is there from its first to its last byte.</summary>
        int Whole(uint place)
        {
            var at = (place + 1L) * sector;
            return at + sector <= file.Length ? (int)at : throw Damaged("a table lies outside of the file");
        }

        static int Word(byte[] bytes, int at) => BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan(at));
        static uint Long(byte[] bytes, int at) => BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(at));
        static ulong Double(byte[] bytes, int at) => BinaryPrimitives.ReadUInt64LittleEndian(bytes.AsSpan(at));
    }
}
