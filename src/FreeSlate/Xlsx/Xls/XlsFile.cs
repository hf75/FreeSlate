using System.Buffers.Binary;
using FreeSlate.Opc;
using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// An Excel 97-2003 file: a compound file ([MS-CFB]) whose stream "Workbook" holds the workbook's records. Before the
/// compound file is read, its structures are checked for what a damaged or hostile file could make of them (chains
/// of sectors that run in circles or outside the file, a table larger than the file), so reading it ends in an
/// <see cref="InvalidDataException"/> and never in a loop or in memory beyond the file's size.
/// </summary>
static class XlsFile
{
    const uint EndOfChain = 0xFFFFFFFE;
    const uint Special = 0xFFFFFFFA;

    /// <summary>The workbook of an .xls file: its stream read, decrypted with the password where it is encrypted.</summary>
    /// <exception cref="InvalidDataException">The file is no Excel 97-2003 workbook, or it is damaged.</exception>
    /// <exception cref="PasswordException">The workbook is encrypted and the password does not open it.</exception>
    public static XlsBook Read(byte[] bytes, string? password)
    {
        var stream = Stream(bytes, out var name);
        if (name == "Book")
            throw new InvalidDataException("The file is an Excel 5.0/95 workbook (BIFF5), which the reader does not take.");
        stream = XlsCrypto.Decrypt(stream, password);
        var book = XlsReader.Read(stream);
        (book.Records, book.File) = (stream, Storages(bytes));
        // The data of pivot tables are encrypted with the workbook, each of their streams as one from its beginning on (measured).
        if (book.File?.Storage(PivotNumbers.Storage) is { } pivots && XlsCrypto.Seal.Of(stream, password) is { } seal)
        {
            foreach (var (_, data) in pivots.Streams)
                seal.Encrypt(data, whole: true);
        }
        (book.Project, book.ProjectSignatures) = Project(book.File);
        return book;
    }

    /// <summary>The file with everything beside the workbook's stream; null for a damaged one, whose workbook is read without it.</summary>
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
    /// The project of the macros, a storage beside the workbook stream, as a file of its own, and its signatures, which are among the workbook's properties; null where there is none, and for a
    /// damaged one, without which the workbook is read.
    /// </summary>
    static (byte[]? Project, IReadOnlyList<(VbaSignatureKind, byte[])> Signatures) Project(CompoundStorage? root)
    {
        try
        {
            return root?.Storage("_VBA_PROJECT_CUR") is { } project && VbaProject.Find(project) != null
                ? (project.As(CompoundStorage.RootName).ToArray(), VbaProject.SignaturesOf(root.Stream(PropertySet.DocumentSummaryStream))) : (null, []);
        }
        catch (InvalidDataException)
        {
            return (null, []);
        }
    }

    /// <summary>The workbook stream of a compound file: "Workbook" (Excel 97 and later) or "Book" (Excel 5.0 and 95).</summary>
    public static byte[] Stream(byte[] bytes, out string name)
    {
        if (!CompoundFile.IsCompoundFile(bytes))
            throw new InvalidDataException("The file is no Excel 97-2003 workbook: it is no compound file.");
        Check(bytes);
        var file = new CompoundFile(bytes);
        foreach (var candidate in new[] { "Workbook", "Book" })
        {
            if (file.Streams.Any(s => s.Equals(candidate, StringComparison.OrdinalIgnoreCase)))
            {
                name = candidate;
                return file.Read(candidate) ?? throw new InvalidDataException("The workbook stream cannot be read.");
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
