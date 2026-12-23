using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Opc;

/// <summary>
/// Writes compound files ([MS-CFB], version 3 with sectors of 512 bytes), the files around encrypted documents and those
/// of Office 97 to 2003: streams in storages, small ones in the mini stream, every storage's entries as a balanced tree.
/// </summary>
static class CompoundFileWriter
{
    const int Sector = 512, MiniSector = 64, Cutoff = 4096, PerSector = Sector / 4;
    const uint Free = 0xFFFFFFFF, End = 0xFFFFFFFE, FatSector = 0xFFFFFFFD, DifatSector = 0xFFFFFFFC, None = 0xFFFFFFFF;

    sealed class Entry(string name, byte[]? data, CompoundStorage? storage = null)
    {
        public readonly string Name = name;
        public readonly byte[]? Data = data;
        public readonly CompoundStorage? Storage = storage;
        public readonly List<Entry> Children = [];
        public int Id;
        public bool Red;
        public uint Left = None, Right = None, Child = None, Start;
    }

    /// <summary>The file with the streams given by their paths, storages and names separated by slashes.</summary>
    public static byte[] Write(params ReadOnlySpan<(string Path, byte[] Data)> streams) => Write(Guid.Empty, streams);

    /// <summary>The same of a file that belongs to a program, whose class its root names.</summary>
    public static byte[] Write(Guid program, params ReadOnlySpan<(string Path, byte[] Data)> streams)
    {
        var root = new Entry(CompoundStorage.RootName, null, program == Guid.Empty ? null : new CompoundStorage { ClassId = program });
        var entries = new List<Entry> { root };
        foreach (var (path, data) in streams)
        {
            var storage = root;
            var names = path.Split('/');
            foreach (var name in names[..^1])
            {
                var next = storage.Children.Find(c => c.Data == null && c.Name == name);
                if (next == null)
                    Add(storage, next = new Entry(name, null));
                storage = next;
            }
            Add(storage, new Entry(names[^1], data));
        }
        return Write(entries);
        void Add(Entry storage, Entry entry)
        {
            entry.Id = entries.Count;
            entries.Add(entry);
            storage.Children.Add(entry);
        }
    }

    /// <summary>The file with a storage as its root, its storages with their classes and times.</summary>
    public static byte[] Write(CompoundStorage root)
    {
        var entries = new List<Entry>();
        Add(null, new Entry(CompoundStorage.RootName, null, root));
        return Write(entries);
        void Add(Entry? parent, Entry entry)
        {
            entry.Id = entries.Count;
            entries.Add(entry);
            parent?.Children.Add(entry);
            if (entry.Storage is not { } storage)
                return;
            foreach (var (name, data) in storage.Streams)
                Add(entry, new Entry(name, data));
            foreach (var inner in storage.Storages)
                Add(entry, new Entry(inner.Name, null, inner));
        }
    }

    static byte[] Write(List<Entry> entries)
    {
        var root = entries[0];
        foreach (var storage in entries.Where(e => e.Data == null))
            storage.Child = Tree(storage.Children);

        // The mini stream: the small streams in sectors of 64 bytes.
        var mini = new MemoryStream();
        var miniFat = new List<uint>();
        foreach (var entry in entries.Where(e => e.Data != null))
        {
            entry.Start = End;
            if (entry.Data!.Length is 0 or >= Cutoff)
                continue;
            entry.Start = (uint)miniFat.Count;
            var count = (entry.Data.Length + MiniSector - 1) / MiniSector;
            for (var k = 1; k <= count; k++)
                miniFat.Add(k == count ? End : (uint)(miniFat.Count + 1));
            mini.Write(entry.Data);
            mini.Write(new byte[count * MiniSector - entry.Data.Length]);
        }

        static int Sectors(long bytes) => (int)((bytes + Sector - 1) / Sector);
        var directorySectors = Sectors(entries.Count * 128L);
        var miniFatSectors = Sectors(miniFat.Count * 4L);
        var miniStreamSectors = Sectors(mini.Length);
        var others = directorySectors + miniFatSectors + miniStreamSectors + entries.Sum(e => e.Data is { Length: >= Cutoff } d ? Sectors(d.Length) : 0);
        int fatSectors = 1, difatSectors = 0;
        while ((long)fatSectors * PerSector < (long)fatSectors + difatSectors + others)
        {
            fatSectors++;
            difatSectors = fatSectors > 109 ? (fatSectors - 109 + PerSector - 2) / (PerSector - 1) : 0;
        }

        // The table of sectors: its own first, then those that say where it goes on, then the file's.
        var fat = new List<uint>(fatSectors * PerSector);
        for (var i = 0; i < fatSectors + difatSectors; i++)
            fat.Add(i < fatSectors ? FatSector : DifatSector);
        uint Chain(int count)
        {
            var start = count == 0 ? End : (uint)fat.Count;
            for (var k = 1; k <= count; k++)
                fat.Add(k == count ? End : (uint)(fat.Count + 1));
            return start;
        }
        var directoryStart = Chain(directorySectors);
        var miniFatStart = Chain(miniFatSectors);
        root.Start = Chain(miniStreamSectors);
        foreach (var entry in entries)
        {
            if (entry.Data is { Length: >= Cutoff } data)
                entry.Start = Chain(Sectors(data.Length));
        }
        while (fat.Count < fatSectors * PerSector)
            fat.Add(Free);

        var output = new MemoryStream(Sector * (1 + fatSectors + difatSectors + others));
        var header = new byte[Sector];
        ((ReadOnlySpan<byte>)[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]).CopyTo(header);
        U16(header, 0x18, 0x3E);
        U16(header, 0x1A, 3);
        U16(header, 0x1C, 0xFFFE);
        U16(header, 0x1E, 9);
        U16(header, 0x20, 6);
        U32(header, 0x2C, (uint)fatSectors);
        U32(header, 0x30, directoryStart);
        U32(header, 0x38, Cutoff);
        U32(header, 0x3C, miniFatStart);
        U32(header, 0x40, (uint)miniFatSectors);
        U32(header, 0x44, difatSectors > 0 ? (uint)fatSectors : End);
        U32(header, 0x48, (uint)difatSectors);
        for (var i = 0; i < 109; i++)
            U32(header, 0x4C + 4 * i, i < fatSectors ? (uint)i : Free);
        output.Write(header);
        Numbers(fat);
        for (var i = 0; i < difatSectors; i++)
        {
            var sector = new uint[PerSector];
            for (var k = 0; k < PerSector - 1; k++)
                sector[k] = 109 + i * (PerSector - 1) + k is var at && at < fatSectors ? (uint)at : Free;
            sector[^1] = i + 1 < difatSectors ? (uint)(fatSectors + i + 1) : End;
            Numbers(sector);
        }

        var directory = new byte[directorySectors * Sector];
        for (var i = 0; i < directorySectors * (Sector / 128); i++)
        {
            var at = i * 128;
            var entry = i < entries.Count ? entries[i] : null;
            U32(directory, at + 0x44, entry?.Left ?? None);
            U32(directory, at + 0x48, entry?.Right ?? None);
            U32(directory, at + 0x4C, entry?.Child ?? None);
            if (entry == null)
                continue;
            var name = Encoding.Unicode.GetBytes(entry.Name);
            name.CopyTo(directory, at);
            U16(directory, at + 0x40, name.Length + 2);
            directory[at + 0x42] = (byte)(entry == root ? 5 : entry.Data == null ? 1 : 2);
            directory[at + 0x43] = (byte)(entry.Red ? 0 : 1);
            if (entry.Storage is { } storage)
            {
                storage.ClassId.TryWriteBytes(directory.AsSpan(at + 0x50));
                U32(directory, at + 0x60, storage.State);
                BinaryPrimitives.WriteUInt64LittleEndian(directory.AsSpan(at + 0x64), entry == root ? 0 : storage.Created);
                BinaryPrimitives.WriteUInt64LittleEndian(directory.AsSpan(at + 0x6C), storage.Modified);
            }
            U32(directory, at + 0x74, entry.Start);
            U32(directory, at + 0x78, (uint)(entry == root ? mini.Length : entry.Data?.Length ?? 0));
        }
        output.Write(directory);
        Numbers(miniFat);
        Pad();
        mini.WriteTo(output);
        Pad();
        foreach (var entry in entries)
        {
            if (entry.Data is not { Length: >= Cutoff } data)
                continue;
            output.Write(data);
            Pad();
        }
        return output.ToArray();

        void Numbers(IEnumerable<uint> values)
        {
            Span<byte> bytes = stackalloc byte[4];
            foreach (var value in values)
            {
                BinaryPrimitives.WriteUInt32LittleEndian(bytes, value);
                output.Write(bytes);
            }
        }
        // What is left of a table's last sector holds free sectors (0xFF), which fits a stream's as well.
        void Pad()
        {
            while (output.Length % Sector != 0)
                output.WriteByte(0xFF);
        }
    }

    /// <summary>
    /// The entries of a storage as a balanced tree in the order of the format, shorter names first and then by capital
    /// letters; the entries of the last, open row are red, all others black, as a red-black tree wants them. The id of
    /// the entry on top.
    /// </summary>
    static uint Tree(List<Entry> entries)
    {
        var order = entries.OrderBy(e => e.Name, CompoundStorage.Order).ToList();
        var deepest = 0;
        while ((2 << deepest) - 1 < order.Count)
            deepest++;
        return Node(0, order.Count - 1, 0);

        uint Node(int from, int to, int level)
        {
            if (from > to)
                return None;
            var middle = (from + to) / 2;
            var entry = order[middle];
            entry.Red = level > 0 && level == deepest;
            entry.Left = Node(from, middle - 1, level + 1);
            entry.Right = Node(middle + 1, to, level + 1);
            return (uint)entry.Id;
        }
    }

    static void U16(byte[] bytes, int at, int value) => BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(at), (ushort)value);

    static void U32(byte[] bytes, int at, uint value) => BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(at), value);
}
