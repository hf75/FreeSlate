using System.Buffers.Binary;
using System.Text;
using FreeSlate.Opc;

namespace FreeSlate.Vba.Storage;

/// <summary>
/// What signatures of a project sign: its text in a plain form, without the compiled code, so that Office may compile it anew and the signature still holds
/// ([MS-OVBA] 2.4.2). Every generation of signatures covers more of the project than the one before. Measured with the signatures Microsoft made of the add-ins that come with
/// Excel (the Solver, the euro tools, the analysis functions and others): all 19 of them hold, those of the third generation with two rules more than the specification has.
/// </summary>
sealed class VbaDigest
{
    const int MostText = 1 << 27;

    readonly CompoundStorage project, code;
    readonly byte[] records;
    readonly VbaDirectory directory;
    readonly VbaRecords output = new();

    VbaDigest(CompoundStorage project)
    {
        this.project = project;
        code = project.Storage("VBA") ?? throw new InvalidDataException("The project has no code.");
        records = VbaCompression.Expand(code.Stream("dir") ?? throw new InvalidDataException("The project has no directory."), 0, MostText);
        directory = VbaDirectory.Read(records);
    }

    /// <summary>The bytes a kind of signature is made of.</summary>
    /// <param name="project">The storage of the project as the file has it: signed are bytes of the file, not what they mean.</param>
    public static byte[] Covered(VbaSignatureKind kind, CompoundStorage project)
    {
        var digest = new VbaDigest(project);
        if (kind == VbaSignatureKind.V3)
        {
            digest.Everything();
            digest.Settings();
        }
        else
        {
            digest.Content();
            if (kind == VbaSignatureKind.Agile)
            {
                foreach (var line in digest.Lines().Where(l => Begins(l, "BaseClass=")))
                    digest.Dialog(line["BaseClass=".Length..]);
            }
        }
        return digest.output.ToArray();
    }

    /// <summary>The records of the directory: the number of each, the size it says, and its bytes.</summary>
    IEnumerable<(ushort Id, uint Size, byte[] Data)> Records()
    {
        var bytes = new VbaBytes(records);
        ushort id;
        do
        {
            id = bytes.Word();
            var size = bytes.Long();
            yield return (id, size, bytes.Next(id == 0x0009 ? 6 : size).ToArray());
        }
        while (id != 0x0010);
    }

    /// <summary>What the first signatures cover: the name, the constants, what kinds of references there are, and the lines of code without the attributes.</summary>
    void Content()
    {
        foreach (var (id, _, data) in Records())
        {
            switch (id)
            {
                case 0x0004 or 0x000C:
                    output.Bytes(data);
                    break;
                case 0x000D:
                    output.Bytes([0x7B]);
                    break;
                case 0x000E:
                    // The record is taken for a text, which ends with its first zero: that is among the bytes of the first number.
                    output.Bytes([.. data.TakeWhile(b => b != 0)]);
                    break;
            }
        }
        foreach (var line in Modules().SelectMany(m => m.Lines).Where(l => !Begins(l, "attribute")))
            output.Bytes(line);
    }

    /// <summary>What those of the third generation cover: nearly all the directory says, and also the attributes but for those every sheet's module has.</summary>
    void Everything()
    {
        foreach (var (id, size, data) in Records().TakeWhile(r => r.Id != 0x0019))
        {
            switch (id)
            {
                // Of some only that they are there and how long.
                case 0x0001 or 0x0003 or 0x0005 or 0x0040 or 0x0006 or 0x003D or 0x0007 or 0x000F or 0x0013:
                    output.Word(id);
                    output.Long(size);
                    break;
                case 0x0002 or 0x0014 or 0x0004 or 0x0008 or 0x0009 or 0x000C or 0x003C or 0x0016 or 0x003E or 0x0033:
                    output.Word(id);
                    output.Long(size);
                    output.Bytes(data);
                    break;
                // Without the size of the whole record, and what names a library in signs of two bytes, while its length still counts the signs: that the specification does not say.
                case 0x000D when data.Length >= 4 && BinaryPrimitives.ReadUInt32LittleEndian(data) is var length && length <= data.Length - 4:
                    output.Word(id);
                    output.Long(length);
                    output.Bytes(Encoding.Unicode.GetBytes(directory.Encoding.GetString(data, 4, (int)length)));
                    output.Bytes(data[(4 + (int)length)..]);
                    break;
                case 0x000E or 0x002F or 0x0030:
                    output.Word(id);
                    output.Bytes(data);
                    break;
            }
        }
        foreach (var (name, marks, lines) in Modules())
        {
            foreach (var mark in marks)
            {
                output.Word(mark);
                output.Long(0);
            }
            var told = false;
            foreach (var line in lines)
            {
                if (Begins(line, "attribute") && (Begins(line, "Attribute VB_Name = ") || Usual.Contains(Encoding.Latin1.GetString(line))))
                    continue;
                output.Bytes(line);
                output.Bytes([0x0A]);
                told = true;
            }
            if (told)
            {
                output.Bytes(name);
                output.Bytes([0x0A]);
            }
        }
        output.Word(0x0010);
        output.Long(0);
    }

    /// <summary>The attributes of the module behind a worksheet, which say nothing of their own.</summary>
    static readonly HashSet<string> Usual =
    [
        "Attribute VB_Base = \"0{00020820-0000-0000-C000-000000000046}\"", "Attribute VB_GlobalNameSpace = False", "Attribute VB_Creatable = False",
        "Attribute VB_PredeclaredId = True", "Attribute VB_Exposed = True", "Attribute VB_TemplateDerived = False", "Attribute VB_Customizable = True",
    ];

    /// <summary>What the text of the project adds for them (the stream PROJECT): its settings but for the protection, and the dialogs where it names them.</summary>
    void Settings()
    {
        var lines = Lines();
        foreach (var line in lines.TakeWhile(l => !Begins(l, "[")))
        {
            if (line.IndexOf('=') is not (> 0 and var at))
                continue;
            var (key, value) = (line[..at], line[(at + 1)..]);
            if (key == "BaseClass")
                Dialog(value);
            if (key is not ("ID" or "Document" or "CMG" or "DPB" or "GC"))
                output.Bytes(Encoding.Latin1.GetBytes(key + (value.Length > 1 && value[0] == '"' && value[^1] == '"' ? value[1..^1] : value)));
        }
        const string Extenders = "[Host Extender Info]";
        if (Array.IndexOf(lines, Extenders) is >= 0 and var start)
            output.Bytes(Encoding.Latin1.GetBytes(Extenders[1..^1] + string.Concat(lines.Skip(start + 1).TakeWhile(l => !Begins(l, "[")))));
    }

    /// <summary>The lines of the project's text, a sign for each of its bytes.</summary>
    string[] Lines() => Encoding.Latin1.GetString(project.Stream("PROJECT") ?? []).Split("\r\n");

    /// <summary>The storage of a dialog: every stream in it filled up with zeros to blocks of 1023 bytes.</summary>
    void Dialog(string module)
    {
        var name = directory.Encoding.GetString(Encoding.Latin1.GetBytes(module));
        if (project.Storage(directory.Modules.Find(m => m.Name.Equals(name, StringComparison.OrdinalIgnoreCase))?.Stream ?? name) is { } storage)
            Take(storage);

        void Take(CompoundStorage storage)
        {
            foreach (var (_, data, inner) in storage.Entries)
            {
                if (inner != null)
                    Take(inner);
                else
                {
                    output.Bytes(data);
                    output.Bytes(new byte[(1023 - data!.Length % 1023) % 1023]);
                }
            }
        }
    }

    /// <summary>The modules in the order of the directory: the name, which marks their records have (a module of procedures, read-only, private), and the lines of the text.</summary>
    IEnumerable<(byte[] Name, List<int> Marks, List<byte[]> Lines)> Modules()
    {
        var (name, stream, marks, offset, left) = (Array.Empty<byte>(), "", new List<int>(), 0u, MostText);
        foreach (var (id, _, data) in Records().SkipWhile(r => r.Id != 0x0019))
        {
            switch (id)
            {
                case 0x0019:
                    (name, stream, marks, offset) = (data, directory.Encoding.GetString(data), [], 0);
                    break;
                case 0x0047:
                    name = data;
                    break;
                case 0x001A when data.Length > 0:
                    stream = directory.Encoding.GetString(data);
                    break;
                case 0x0032 when data.Length > 1:
                    stream = Encoding.Unicode.GetString(data);
                    break;
                case 0x0031 when data.Length == 4:
                    offset = BinaryPrimitives.ReadUInt32LittleEndian(data);
                    break;
                case 0x0021 or 0x0025 or 0x0028:
                    marks.Add(id);
                    break;
                case 0x002B:
                    var text = VbaCompression.Expand(code.Stream(stream) ?? throw new InvalidDataException("The project has no text for one of its modules."), offset <= int.MaxValue ? (int)offset : -1, left);
                    left -= text.Length;
                    yield return (name, marks, Split(text));
                    break;
            }
        }
    }

    static List<byte[]> Split(byte[] text)
    {
        var (lines, start) = (new List<byte[]>(), 0);
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] == 0x0D || text[i] == 0x0A && (i == 0 || text[i - 1] != 0x0D))
                lines.Add(text[start..i]);
            if (text[i] is 0x0D or 0x0A)
                start = i + 1;
        }
        // What follows the last end of a line is one more only where something is there, unlike the specification has it: so the module of a sheet without code adds nothing.
        if (start < text.Length)
            lines.Add(text[start..]);
        return lines;
    }

    static bool Begins(string line, string word) => line.StartsWith(word, StringComparison.OrdinalIgnoreCase);

    static bool Begins(byte[] line, string word)
    {
        for (var i = 0; i < word.Length; i++)
        {
            if (i >= line.Length || char.ToLowerInvariant((char)line[i]) != char.ToLowerInvariant(word[i]))
                return false;
        }
        return true;
    }
}
