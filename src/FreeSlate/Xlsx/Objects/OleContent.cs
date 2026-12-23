using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// What the part of an embedded object holds: a file, its name, and the program it belongs to. A file of Office 2007 or
/// later is the part itself. All others stand in a compound file ([MS-CFB]), which streams of certain names tell apart: a
/// file of any kind stands with its name in the one Windows' packager writes ([MS-OLEDS] 2.3.6), a newer file in a stream
/// called Package, a PDF file in one called CONTENTS; and the files of Office before 2007 are compound files themselves.
/// </summary>
/// <param name="ProgramId">The program by the id Windows knows it by: Word.Document.12.</param>
/// <param name="FileName">What the file is called, without a path.</param>
/// <param name="Stream">The stream of the part the file stands in; null where the part is the file.</param>
sealed record OleContent(string ProgramId, string FileName, byte[] Data, string? Stream = null)
{
    const string Native = "\u0001Ole10Native", Described = "\u0001CompObj", Inner = "Package", Contents = "CONTENTS";

    /// <summary>The largest part of a package within that is read to find out what it is.</summary>
    const int Most = 1 << 20;

    /// <summary>A kind of file that is a package of its own, as the files of Office are since 2007.</summary>
    /// <param name="Main">What the type of its main part says of it.</param>
    /// <param name="Part">What Excel calls the part of one that is embedded.</param>
    internal sealed record Kind(string Extension, string Program, string Main, string ContentType, string Part);

    static readonly Kind[] Kinds =
    [
        new(".xlsx", "Excel.Sheet.12", "spreadsheetml.sheet.main+xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "Microsoft_Excel_Worksheet"),
        new(".xlsm", "Excel.SheetMacroEnabled.12", "ms-excel.sheet.macroEnabled.main+xml", "application/vnd.ms-excel.sheet.macroEnabled.12", "Microsoft_Excel_Macro-Enabled_Worksheet"),
        new(".xlsb", "Excel.SheetBinaryMacroEnabled.12", "ms-excel.sheet.binary.macroEnabled.main", "application/vnd.ms-excel.sheet.binary.macroEnabled.12", "Microsoft_Excel_Binary_Worksheet"),
        new(".docx", "Word.Document.12", "wordprocessingml.document.main+xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "Microsoft_Word_Document"),
        new(".docm", "Word.DocumentMacroEnabled.12", "ms-word.document.macroEnabled.main+xml", "application/vnd.ms-word.document.macroEnabled.12", "Microsoft_Word_Macro-Enabled_Document"),
        new(".pptx", "PowerPoint.Show.12", "presentationml.presentation.main+xml", "application/vnd.openxmlformats-officedocument.presentationml.presentation", "Microsoft_PowerPoint_Presentation"),
        new(".pptm", "PowerPoint.ShowMacroEnabled.12", "ms-powerpoint.presentation.macroEnabled.main+xml", "application/vnd.ms-powerpoint.presentation.macroEnabled.12", "Microsoft_PowerPoint_Macro-Enabled_Presentation"),
    ];

    /// <summary>The classes the root of a compound file names, of the programs whose files are most often embedded, and what such files are called.</summary>
    static readonly (string Class, string Program, string Extension)[] Classes =
    [
        ("00020820-0000-0000-C000-000000000046", "Excel.Sheet.8", ".xls"), ("00020821-0000-0000-C000-000000000046", "Excel.Chart.8", ".xls"), ("00020906-0000-0000-C000-000000000046", "Word.Document.8", ".doc"),
        ("64818D10-4F9B-11CF-86EA-00AA00B929E8", "PowerPoint.Show.8", ".ppt"), ("64818D11-4F9B-11CF-86EA-00AA00B929E8", "PowerPoint.Slide.8", ".ppt"),
        ("00020803-0000-0000-C000-000000000046", "MSGraph.Chart.8", ".bin"), ("B801CA65-A1FC-11D0-85AD-444553540000", "AcroExch.Document", ".pdf"), (Packager, Inner, ".bin"),
    ];

    /// <summary>The class of the packager's objects, as Excel writes it (measured).</summary>
    const string Packager = "0003000C-0000-0000-C000-000000000046";

    /// <summary>The kind of package a file is; null for any other file.</summary>
    internal static Kind? KindOf(byte[] file)
    {
        if (file is not [0x50, 0x4B, ..])
            return null;
        try
        {
            using var zip = new ZipArchive(new MemoryStream(file), ZipArchiveMode.Read);
            if (zip.GetEntry("[Content_Types].xml") is not { Length: > 0 and <= Most } types)
                return null;
            using var reader = new StreamReader(types.Open(), Encoding.UTF8);
            // No more than the package said, whatever comes out of it.
            var said = new char[Most];
            var text = new string(said, 0, reader.ReadBlock(said));
            return Array.Find(Kinds, k => text.Contains(k.Main, StringComparison.OrdinalIgnoreCase));
        }
        catch (InvalidDataException)
        {
            return null;
        }
    }

    /// <summary>What a part holds.</summary>
    /// <param name="part">The part's name, which is the file's where nothing better is known.</param>
    /// <param name="said">What the sheet calls the program: its id, or what the program calls its files in the language of the Excel that wrote it.</param>
    public static OleContent Read(byte[] bytes, string part, string contentType, string said)
    {
        var name = Leaf(part) ?? "Object";
        if (!CompoundFile.IsCompoundFile(bytes))
        {
            var kind = Array.Find(Kinds, k => name.EndsWith(k.Extension, StringComparison.OrdinalIgnoreCase) || k.ContentType.Equals(contentType, StringComparison.OrdinalIgnoreCase)) ?? KindOf(bytes);
            return new OleContent(kind?.Program ?? said, kind == null ? name : Called(name, kind.Extension), bytes);
        }
        CompoundFile file;
        try
        {
            file = new CompoundFile(bytes);
        }
        catch (InvalidDataException)
        {
            return new OleContent(said, name, bytes);
        }
        var known = Array.Find(Classes, c => new Guid(c.Class) == file.RootClass);
        var program = Program(file.Read(Described)) ?? known.Program;
        if (file.Read(Native) is { } native)
        {
            var (called, data) = Unpacked(native);
            return new OleContent(program ?? Inner, called ?? Called(name, ".bin"), data, Native);
        }
        if (file.Read(Inner) is { Length: > 0 } inner)
        {
            var kind = KindOf(inner);
            return new OleContent(kind?.Program ?? program ?? said, Called(name, kind?.Extension ?? ".bin"), inner, Inner);
        }
        if (file.Read(Contents) is { } contents && contents.AsSpan().StartsWith("%PDF"u8))
            return new OleContent(program ?? "AcroExch.Document", Called(name, ".pdf"), contents, Contents);
        // The file of a program from before 2007 itself, by the class or by the stream it keeps its contents in.
        if (program == null)
        {
            var streams = file.Streams.ToHashSet(StringComparer.OrdinalIgnoreCase);
            known = Array.Find(Classes, c => c.Program == (streams.Contains("Workbook") || streams.Contains("Book") ? "Excel.Sheet.8" : streams.Contains("WordDocument") ? "Word.Document.8" : streams.Contains("PowerPoint Document") ? "PowerPoint.Show.8" : ""));
            program = known.Program;
        }
        else
            known = Array.Find(Classes, c => c.Program == program);
        return new OleContent(program ?? said, known.Extension is { } extension ? Called(name, extension) : name, bytes);
    }

    static string Called(string name, string extension) => name.EndsWith(extension, StringComparison.OrdinalIgnoreCase) ? name : (name.LastIndexOf('.') is > 0 and var dot ? name[..dot] : name) + extension;

    /// <summary>
    /// The last part of a path, without what no file is called by: a name out of a file may be used to save one. Null where
    /// nothing is left.
    /// </summary>
    public static string? Leaf(string path)
    {
        var name = path[(path.LastIndexOfAny(['/', '\\', ':']) + 1)..];
        name = string.Concat(name.Where(c => !char.IsControl(c) && !"\"*<>?|".Contains(c))).Trim().TrimEnd('.');
        return name.Length > 0 ? name[^Math.Min(name.Length, 255)..] : null;
    }

    /// <summary>
    /// The id of the program an object belongs to, out of the stream that describes it ([MS-OLEDS] 2.3.8): what users call
    /// its files, the format they have on the clipboard, and then the id, though the format says of that only that it is to
    /// be passed over; it is there in the files of all versions of Office (measured in the corpus).
    /// </summary>
    static string? Program(byte[]? described)
    {
        if (described == null)
            return null;
        var at = 28;
        var length = (int)Math.Min(Number(described, at), int.MaxValue / 2);
        at += 4 + length;
        var format = Number(described, at);
        // A format by its number, by its name, or none.
        at += format >= 0xFFFFFFFE ? 8 : 4 + (int)Math.Min(format, int.MaxValue / 4);
        length = (int)Math.Min(Number(described, at), 0x28);
        if (length < 2 || at + 4 + length > described.Length)
            return null;
        var id = Encoding.Latin1.GetString(described, at + 4, length - 1);
        return id.All(c => char.IsAsciiLetterOrDigit(c) || c is '.' or '_' or '-') ? id : null;
    }

    static uint Number(byte[] bytes, int at) => at >= 0 && at + 4 <= bytes.Length ? BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(at)) : 0;

    // ---------------------------------------------------------------- the packager's stream

    /// <summary>
    /// The file in the packager's stream and its name: after the length of the rest and the number 2 the name it is shown
    /// by and its path, each up to a zero, the number 0x30000, the path it was put under for the while, the file, and in
    /// newer ones the three once more in UTF-16 (measured in files of Excel). A stream made otherwise holds the bytes a
    /// program of the days before gave for its object.
    /// </summary>
    static (string? Name, byte[] Data) Unpacked(byte[] native)
    {
        var at = 6;
        string? Text()
        {
            var end = at < native.Length ? Array.IndexOf(native, (byte)0, at) : -1;
            if (end < 0)
                return null;
            var text = Encoding.Latin1.GetString(native, at, end - at);
            at = end + 1;
            return text;
        }
        if (native.Length > 6 && BinaryPrimitives.ReadUInt16LittleEndian(native.AsSpan(4)) == 2 && Text() is { } label && Text() is { } path && Number(native, at) == 0x30000)
        {
            var skipped = Number(native, at + 4);
            var from = at + 8L + skipped;
            if (from + 4 <= native.Length && Number(native, (int)from) is var size && from + 4 + size <= native.Length)
            {
                at = (int)(from + 4 + size);
                var wide = new List<string>();
                while (wide.Count < 3 && at + 4 <= native.Length && Number(native, at) is var length && at + 4 + 2L * length <= native.Length)
                {
                    wide.Add(Encoding.Unicode.GetString(native, at + 4, 2 * (int)length));
                    at += 4 + 2 * (int)length;
                }
                if (wide.Count == 3)
                    (label, path) = (wide[1], wide[2]);
                // The name it is shown by may be any words: then the path has the file's.
                var (shown, called) = (Leaf(label), Leaf(path));
                return (shown?.Contains('.') == true ? shown : called ?? shown, native[(int)(from + 4)..(int)(from + 4 + size)]);
            }
        }
        return (null, native.Length > 4 ? native[4..] : []);
    }

    /// <summary>A file with its name as the packager of Windows holds it. Where Excel names the paths it had, here is the name alone.</summary>
    static byte[] Packed(string name, byte[] file)
    {
        var bytes = new MemoryStream();
        using var output = new BinaryWriter(bytes);
        void Text(bool counted)
        {
            var text = Encoding.Latin1.GetBytes(string.Concat(name.Select(c => c < 256 ? c : '_')));
            if (counted)
                output.Write(text.Length + 1);
            output.Write(text);
            output.Write((byte)0);
        }
        output.Write(0);
        output.Write((ushort)2);
        Text(false);
        Text(false);
        output.Write(0x30000);
        Text(true);
        output.Write(file.Length);
        output.Write(file);
        for (var i = 0; i < 3; i++)
        {
            output.Write(name.Length);
            output.Write(Encoding.Unicode.GetBytes(name));
        }
        output.Flush();
        var made = bytes.ToArray();
        BinaryPrimitives.WriteInt32LittleEndian(made, made.Length - 4);
        return made;
    }

    /// <summary>The part of an embedded file of any kind, as Excel writes one it has let the packager embed (measured).</summary>
    public static byte[] Pack(string name, byte[] file)
    {
        var described = new MemoryStream();
        using var output = new BinaryWriter(described);
        output.Write([0x01, 0x00, 0xFE, 0xFF, 0x03, 0x0A, 0x00, 0x00, 0xFF, 0xFF, 0xFF, 0xFF]);
        output.Write(new Guid(Packager).ToByteArray());
        output.Write(12);
        output.Write("OLE Package\0"u8);
        output.Write(0);
        output.Write(8);
        output.Write("Package\0"u8);
        output.Write(0x71B239F4);
        output.Write(new byte[12]);
        output.Flush();
        return CompoundFileWriter.Write(new Guid(Packager), (Described, described.ToArray()), (Native, Packed(name, file)));
    }

    /// <summary>The part with another file in the place of the one it holds.</summary>
    public byte[] With(byte[] part, byte[] file)
    {
        if (Stream == null)
            return file;
        if (Stream == Native)
            return Pack(FileName, file);
        var old = new CompoundFile(part);
        return CompoundFileWriter.Write(old.RootClass, [.. old.Streams.Distinct(StringComparer.OrdinalIgnoreCase).Select(s => (s, s.Equals(Stream, StringComparison.OrdinalIgnoreCase) ? file : old.Read(s)!))]);
    }
}
