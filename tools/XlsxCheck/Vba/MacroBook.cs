using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using FreeSlate.Opc;

namespace XlsxCheck.Vba;

/// <summary>
/// A macro-enabled workbook made of the source text of its modules alone ([MS-OVBA]), without the compiled form that Excel
/// keeps beside it: Excel compiles it when it runs. So Excel can be asked what a program in VBA does without access to its
/// editor, which only the user can allow.
/// </summary>
public static class MacroBook
{
    /// <summary>What the source text of a class begins with, behind its name: a module that begins so becomes a class, every other a standard module.</summary>
    public const string ClassHead = "Attribute VB_Base = \"0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}\"\nAttribute VB_GlobalNameSpace = False\nAttribute VB_Creatable = False\n"
        + "Attribute VB_PredeclaredId = False\nAttribute VB_Exposed = False\nAttribute VB_TemplateDerived = False\nAttribute VB_Customizable = False\n";

    /// <summary>Whether a module of the name is the one of the workbook or of its sheet.</summary>
    public static bool IsDocument(string name) => name is "ThisWorkbook" or "Sheet1";

    /// <summary>A workbook with one sheet ("Sheet1") and modules, each a name and its source text; one named "ThisWorkbook" or "Sheet1" is the code behind that.</summary>
    public static byte[] Make(params ReadOnlySpan<(string Name, string Source)> modules)
    {
        if (DialogBook.Has(modules))
            return DialogBook.Make(modules);
        using var file = new MemoryStream();
        using (var zip = new ZipArchive(file, ZipArchiveMode.Create, leaveOpen: true))
        {
            const string Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n", Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                Relationships = "http://schemas.openxmlformats.org/package/2006/relationships", Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            Text("[Content_Types].xml", $"{Head}<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"bin\" ContentType=\"application/vnd.ms-office.vbaProject\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.ms-excel.sheet.macroEnabled.main+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/></Types>");
            Text("_rels/.rels", $"{Head}<Relationships xmlns=\"{Relationships}\"><Relationship Id=\"rId1\" Type=\"{Office}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            Text("xl/workbook.xml", $"{Head}<workbook xmlns=\"{Main}\" xmlns:r=\"{Office}\"><workbookPr codeName=\"ThisWorkbook\"/><sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
            Text("xl/_rels/workbook.xml.rels", $"{Head}<Relationships xmlns=\"{Relationships}\"><Relationship Id=\"rId1\" Type=\"{Office}/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"http://schemas.microsoft.com/office/2006/relationships/vbaProject\" Target=\"vbaProject.bin\"/></Relationships>");
            Text("xl/worksheets/sheet1.xml", $"{Head}<worksheet xmlns=\"{Main}\"><sheetPr codeName=\"Sheet1\"/><sheetData/></worksheet>");
            Bytes("xl/vbaProject.bin", Project(modules));

            void Text(string name, string text) => Bytes(name, new UTF8Encoding(false).GetBytes(text));
            void Bytes(string name, byte[] bytes)
            {
                using var entry = zip.CreateEntry(name).Open();
                entry.Write(bytes);
            }
        }
        return file.ToArray();
    }

    static byte[] Project(ReadOnlySpan<(string Name, string Source)> modules)
    {
        const string Id = "{8F2A5E10-5B1C-4C6E-9D3A-0C1B2A3D4E5F}";
        var all = new List<(string Name, string Source, bool Document)>
        {
            ("ThisWorkbook", Document("ThisWorkbook", "00020819"), true),
            ("Sheet1", Document("Sheet1", "00020820"), true),
        };
        foreach (var (name, source) in modules)
        {
            var body = source.ReplaceLineEndings("\r\n");
            var known = all.FindIndex(m => m.Document && m.Name == name);
            if (known >= 0)
                all[known] = (name, all[known].Source + body, true);
            else
                all.Add((name, $"Attribute VB_Name = \"{name}\"\r\n{body}", false));
        }

        static string Document(string name, string type) =>
            $"Attribute VB_Name = \"{name}\"\r\nAttribute VB_Base = \"0{{{type}-0000-0000-C000-000000000046}}\"\r\nAttribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\n"
            + "Attribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = True\r\nAttribute VB_TemplateDerived = False\r\nAttribute VB_Customizable = True\r\n";

        // The stream "dir": who the project is, what it refers to, which modules it has (2.3.4.2).
        var dir = new MemoryStream();
        Record(0x0001, Four(3));
        Record(0x0002, Four(0x409));
        Record(0x0014, Four(0x409));
        Record(0x0003, Two(1252));
        Record(0x0004, Ansi("VBAProject"));
        Record(0x0005, []);
        Record(0x0040, []);
        Record(0x0006, []);
        Record(0x003D, []);
        Record(0x0007, Four(0));
        Record(0x0008, Four(0));
        dir.Write([0x09, 0x00, 0x04, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x00]);
        Record(0x000C, []);
        Record(0x003C, []);
        Reference("stdole", "*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation");
        Reference("Office", "*\\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#C:\\Program Files\\Common Files\\Microsoft Shared\\OFFICE16\\MSO.DLL#Microsoft Office 16.0 Object Library");
        Record(0x000F, Two(all.Count));
        Record(0x0013, Two(0xFFFF));
        foreach (var (name, source, document) in all)
        {
            Record(0x0019, Ansi(name));
            Record(0x0047, Encoding.Unicode.GetBytes(name));
            Record(0x001A, Ansi(name));
            Record(0x0032, Encoding.Unicode.GetBytes(name));
            Record(0x001C, []);
            Record(0x0048, []);
            Record(0x0031, Four(0));
            Record(0x001E, Four(0));
            Record(0x002C, Two(0xFFFF));
            Record(document || IsClass(source) ? 0x0022 : 0x0021, []);
            Record(0x002B, []);
        }
        Record(0x0010, []);

        void Record(int id, byte[] data)
        {
            dir.Write(Two(id));
            dir.Write(Four(data.Length));
            dir.Write(data);
        }
        void Reference(string name, string library)
        {
            Record(0x0016, Ansi(name));
            Record(0x003E, Encoding.Unicode.GetBytes(name));
            Record(0x000D, [.. Four(library.Length), .. Ansi(library), 0, 0, 0, 0, 0, 0]);
        }

        var text = new StringBuilder($"ID=\"{Id}\"\r\n");
        foreach (var (name, source, document) in all)
            text.Append(document ? $"Document={name}/&H00000000\r\n" : IsClass(source) ? $"Class={name}\r\n" : $"Module={name}\r\n");
        text.Append("Name=\"VBAProject\"\r\nHelpContextID=\"0\"\r\nVersionCompatible32=\"393222000\"\r\n");
        text.Append($"CMG=\"{Hidden(Id, [0, 0, 0, 0])}\"\r\nDPB=\"{Hidden(Id, [0])}\"\r\nGC=\"{Hidden(Id, [0xFF])}\"\r\n\r\n");
        text.Append("[Host Extender Info]\r\n&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000\r\n\r\n[Workspace]\r\n");
        foreach (var (name, _, _) in all)
            text.Append($"{name}=0, 0, 0, 0, C\r\n");

        var streams = new List<(string, byte[])>
        {
            ("PROJECT", Ansi(text.ToString())),
            ("VBA/_VBA_PROJECT", [0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x00, 0x00]),
            ("VBA/dir", Compress(dir.ToArray())),
        };
        foreach (var (name, source, _) in all)
            streams.Add(("VBA/" + name, Compress(Ansi(source))));
        return CompoundFileWriter.Write([.. streams]);
    }

    static bool IsClass(string source) => source.Contains("Attribute VB_Base = \"0{FCFB3D2A-", StringComparison.Ordinal);

    static byte[] Ansi(string text) => CodePagesEncodingProvider.Instance.GetEncoding(1252)!.GetBytes(text);
    static byte[] Two(int value) => [(byte)value, (byte)(value >> 8)];

    static byte[] Four(int value)
    {
        var bytes = new byte[4];
        BinaryPrimitives.WriteInt32LittleEndian(bytes, value);
        return bytes;
    }

    /// <summary>A field of the stream "PROJECT" as it hides them (2.4.3.2): the project may be seen and has no password.</summary>
    static string Hidden(string id, byte[] data)
    {
        const byte Seed = 0x10;
        var key = (byte)id.Sum(c => c);
        var output = new List<byte> { Seed, Seed ^ 2, (byte)(Seed ^ key) };
        var (plain, last, before) = (key, output[2], output[1]);
        foreach (var next in (byte[])[.. Four(data.Length), .. data])
        {
            var hidden = (byte)(next ^ (byte)(before + plain));
            output.Add(hidden);
            (before, last, plain) = (last, hidden, next);
        }
        return Convert.ToHexString([.. output]);
    }

    /// <summary>The compression of streams (2.4.1): pieces of 4096 bytes, in each repeated texts as copies of earlier ones.</summary>
    public static byte[] Compress(byte[] data)
    {
        var output = new MemoryStream();
        output.WriteByte(1);
        for (var start = 0; start < data.Length; start += 4096)
        {
            var end = Math.Min(start + 4096, data.Length);
            var chunk = new MemoryStream();
            var at = start;
            while (at < end)
            {
                var (flags, tokens) = (0, new MemoryStream());
                for (var bit = 0; bit < 8 && at < end; bit++)
                {
                    var lengthBits = 16 - OffsetBits(at - start);
                    var (length, offset) = (0, 0);
                    for (var from = at - 1; from >= start; from--)
                    {
                        var same = 0;
                        while (at + same < end && data[from + same] == data[at + same])
                            same++;
                        if (same > length)
                            (length, offset) = (same, at - from);
                    }
                    if (length >= 3)
                    {
                        length = Math.Min(length, (0xFFFF >> (16 - lengthBits)) + 3);
                        flags |= 1 << bit;
                        tokens.Write(Two(offset - 1 << lengthBits | length - 3));
                        at += length;
                    }
                    else
                        tokens.WriteByte(data[at++]);
                }
                chunk.WriteByte((byte)flags);
                chunk.Write(tokens.ToArray());
            }
            var piece = chunk.ToArray();
            if (piece.Length > 4096)
            {
                // Nothing repeats: the piece as it is, which then has to be a full one.
                piece = new byte[4096];
                data.AsSpan(start, end - start).CopyTo(piece);
                output.Write(Two(4095 | 3 << 12));
            }
            else
                output.Write(Two(piece.Length - 1 | 3 << 12 | 1 << 15));
            output.Write(piece);
        }
        return output.ToArray();

        static int OffsetBits(int position)
        {
            var bits = 4;
            while (1 << bits < position)
                bits++;
            return bits;
        }
    }
}
