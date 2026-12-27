using System.Buffers.Binary;
using FreeSlate.Opc;
using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// An .xls file. That of Excel 97 to 2003 is a compound file ([MS-CFB]) whose stream "Workbook" holds the workbook's
/// records, that of Excel 5.0 and 95 one with a stream "Book"; a file of Excel 2, 3 or 4 is the stream of records
/// itself. Before a compound file is read, its structures are checked for what a damaged or hostile file could make of
/// them (chains of sectors that run in circles or outside the file, a table larger than the file), so reading it ends
/// in an <see cref="InvalidDataException"/> and never in a loop or in memory beyond the file's size.
/// </summary>
static class XlsFile
{
    const uint EndOfChain = 0xFFFFFFFE;
    const uint Special = 0xFFFFFFFA;

    /// <summary>The workbook of an .xls file: its stream read, decrypted with the password where it is encrypted.</summary>
    /// <param name="sheetName">The name of the sheet of a file that is a single sheet (Excel 2, 3 and 4), which the file does not say.</param>
    /// <exception cref="InvalidDataException">The file is no .xls workbook, or it is damaged.</exception>
    /// <exception cref="PasswordException">The workbook is encrypted and the password does not open it.</exception>
    public static XlsBook Read(byte[] bytes, string? password, string sheetName = "Sheet1")
    {
        if (IsRecords(bytes))
            return XlsReader.Read(XlsCrypto.Decrypt(bytes, password), sheetName);
        var stream = XlsCrypto.Decrypt(Stream(bytes, out _), password);
        var book = XlsReader.Read(stream, sheetName);
        var root = new Lazy<CompoundStorage?>(() => Opened(Storages(bytes), stream, password));
        book.Storage = name => root.Value?.Storage(name);
        book.Stream = name => root.Value?.Stream(name);
        if (book.Version < 0x0600)
            return book;
        (book.Records, book.File) = (stream, root.Value);
        if (book.File is not { } file)
            return book;
        // The data of pivot tables are encrypted with the workbook, each of their streams as one from its beginning on (measured).
        if (file.Storage(PivotNumbers.Storage) is { } pivots && XlsCrypto.Seal.Of(stream, password) is { } seal)
        {
            foreach (var (_, data) in pivots.Streams)
                seal.Encrypt(data, whole: true);
        }
        (book.Project, book.ProjectSignatures) = Project(file);
        return book;
    }

    /// <summary>
    /// The storages beside the workbook's stream: the project of the macros, the objects of other programs. Null for a
    /// damaged file, whose workbook is read without them.
    /// </summary>
    static CompoundStorage? Storages(byte[] bytes)
    {
        try
        {
            return CompoundStorage.Read(bytes);
        }
        catch (InvalidDataException)
        {
            return null;
        }
    }

    /// <summary>
    /// The storages with those a password of the later kind hides ([MS-XLS] 2.2.10) in their places: the controls, the objects
    /// of other programs, the properties. The project of the macros is never hidden.
    /// </summary>
    static CompoundStorage? Opened(CompoundStorage? file, byte[] stream, string? password)
    {
        if (file?.Stream(XlsCrypto.Seal.Hidden) is not { } hidden || XlsCrypto.Seal.Of(stream, password) is not { } seal)
            return file;
        foreach (var (name, data, isStream) in seal.Open(hidden))
        {
            if (isStream)
                file.Set(name, data);
            else if (CompoundFile.IsCompoundFile(data) && Storages(data) is { } storage)
            {
                file.Remove(name);
                file.Add(storage.As(name));
            }
        }
        return file;
    }

    /// <summary>
    /// The project of the macros, a storage beside the workbook stream, as a file of its own, and its signatures, which are
    /// among the workbook's properties; null where there is none, and for a damaged one, without which the workbook is read.
    /// </summary>
    static (byte[]? Project, IReadOnlyList<(VbaSignatureKind, byte[])> Signatures) Project(CompoundStorage root)
    {
        try
        {
            return root.Storage("_VBA_PROJECT_CUR") is { } project && VbaProject.Find(project) != null
                ? (project.As(CompoundStorage.RootName).ToArray(), VbaProject.SignaturesOf(root.Stream(PropertySet.DocumentSummaryStream))) : (null, []);
        }
        catch (InvalidDataException)
        {
            return (null, []);
        }
    }

    /// <summary>Whether a file is a stream of records itself, without a compound file around it: a BOF record begins it.</summary>
    public static bool IsRecords(ReadOnlySpan<byte> bytes) => bytes is [0x09, 0x00 or 0x02 or 0x04 or 0x08, >= 4 and <= 32, 0x00, ..];

    /// <summary>
    /// The workbook stream of a compound file: "Workbook" (Excel 97 and later) or "Book" (Excel 5.0 and 95). It lies in the
    /// file's root; storages inside it hold embedded workbooks and charts, whose streams have the same names.
    /// </summary>
    public static byte[] Stream(byte[] bytes, out string name)
    {
        if (!CompoundFile.IsCompoundFile(bytes))
            throw new InvalidDataException("The file is no Excel 97-2003 workbook: it is no compound file.");
        Check(bytes);
        var file = new CompoundFile(bytes);
        foreach (var candidate in new[] { "Workbook", "Book" })
        {
            if (file.ReadRoot(candidate) is { } stream)
            {
                name = candidate;
                return stream;
            }
        }
        throw new InvalidDataException("The file is no Excel workbook: its compound file has no workbook stream.");
    }

    /// <summary>
    /// Checks the structures of a compound file the reader of compound files walks: the header's sizes, the sectors
    /// of the allocation table and its extension, and the chains of the directory, the small sectors' table and the
    /// small sectors' stream, the workbook's stream; each chain ends within the file without coming back on itself.
    /// </summary>
    static void Check(byte[] data)
    {
        static InvalidDataException Damaged(string what) => new($"The compound file is damaged: {what}.");
        uint U32(int at) => at + 4 <= data.Length ? BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(at)) : EndOfChain;
        var shift = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(0x1E));
        var miniShift = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(0x20));
        if (shift is not (9 or 12) || miniShift != 6)
            throw Damaged("its sector sizes are none the format has");
        if (U32(0x38) != 4096)
            throw Damaged("its small streams' limit is not 4096 bytes");
        var size = 1 << shift;
        var sectors = (int)Math.Max(0, (data.Length - size + size - 1L) / size);
        int Offset(uint sector) => (int)Math.Min((sector + 1L) * size, data.Length);

        // The sectors of the allocation table: 109 in the header, the others in a chain of their own.
        var fatSectors = new List<uint>();
        var seen = new bool[Math.Max(sectors, 1)];
        void Table(uint sector)
        {
            if (sector >= Special)
                return;
            if (sector >= sectors || seen[sector])
                throw Damaged("a sector of its allocation table lies outside it or twice in it");
            seen[sector] = true;
            fatSectors.Add(sector);
        }
        for (var i = 0; i < 109; i++)
            Table(U32(0x4C + i * 4));
        var difat = U32(0x44);
        var perSector = size / 4 - 1;
        var visited = new HashSet<uint>();
        while (difat < Special)
        {
            if (difat >= sectors || !visited.Add(difat))
                throw Damaged("the chain of its allocation table's sectors runs outside it or in a circle");
            var offset = Offset(difat);
            for (var i = 0; i < perSector; i++)
                Table(U32(offset + i * 4));
            difat = U32(offset + perSector * 4);
        }

        // The allocation table: each sector's next one.
        var fat = new uint[fatSectors.Count * (size / 4)];
        for (var s = 0; s < fatSectors.Count; s++)
        {
            var offset = Offset(fatSectors[s]);
            for (var i = 0; i < size / 4; i++)
                fat[s * (size / 4) + i] = U32(offset + i * 4);
        }

        void Chain(uint start, string what)
        {
            var passed = new HashSet<uint>();
            for (var sector = start; sector < Special;)
            {
                if (sector >= sectors || sector >= fat.Length)
                    throw Damaged($"the chain of {what} runs outside the file");
                if (!passed.Add(sector))
                    throw Damaged($"the chain of {what} runs in a circle");
                sector = fat[sector];
            }
        }
        var directoryStart = U32(0x30);
        Chain(directoryStart, "its directory");
        Chain(U32(0x3C), "its small sectors' table");

        // The directory: the root's chain (the small sectors' stream) and the workbook stream's.
        var entries = new List<(string Name, int Type, uint Start, long Length)>();
        var passedDirectory = new HashSet<uint>();
        for (var sector = directoryStart; sector < Special && passedDirectory.Add(sector) && sector < fat.Length;)
        {
            var offset = Offset(sector);
            for (var at = offset; at + 128 <= Math.Min(offset + size, data.Length); at += 128)
            {
                var nameLength = Math.Clamp(BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(at + 0x40)), (ushort)2, (ushort)64);
                var entryName = System.Text.Encoding.Unicode.GetString(data, at, nameLength - 2);
                var type = data[at + 0x42];
                var start = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(at + 0x74));
                var length = (long)BinaryPrimitives.ReadUInt64LittleEndian(data.AsSpan(at + 0x78));
                if (shift == 9)
                    length &= 0xFFFFFFFF;
                entries.Add((entryName, type, start, length));
            }
            sector = fat[sector];
        }
        if (entries.Count == 0 || entries[0].Type != 5)
            throw Damaged("its directory has no root");
        Chain(entries[0].Start, "its small sectors' stream");
        foreach (var (name, type, start, length) in entries)
        {
            if (type != 2 || !(name.Equals("Workbook", StringComparison.OrdinalIgnoreCase) || name.Equals("Book", StringComparison.OrdinalIgnoreCase)))
                continue;
            if (length > data.Length)
                throw Damaged("its workbook stream is longer than the file");
            if (length >= 4096)
                Chain(start, "the workbook stream");
        }
    }
}
