using System.Text;

namespace FreeSlate.Vba.Storage;

/// <summary>
/// The stream "dir" of a project ([MS-OVBA] 2.3.4.2): what the project is, which libraries it refers to, which modules it has and
/// where in their streams their text begins.
/// </summary>
sealed class VbaDirectory
{
    /// <summary>The platform it was saved on: Windows with 32 bits (1) or 64 (3), a Macintosh (2).</summary>
    public uint Platform = 3;

    public uint? Compatibility;
    public uint Language = 0x409, CallLanguage = 0x409;
    public int CodePage = 1252;
    public string Name = "", Description = "", HelpFile = "", Constants = "";
    public uint HelpContext, Flags, Major = 1;
    public int Minor = 1;
    public readonly List<VbaReference> References = [];
    public readonly List<Module> Modules = [];

    public sealed class Module
    {
        public string Name = "", Stream = "", Description = "";
        public uint Offset, HelpContext;
        public bool Procedures, ReadOnly, Private;
    }

    public Encoding Encoding => TextOf(CodePage);

    /// <summary>The encoding of a code page; Western European where the system's own is meant (0) or none is known by the number.</summary>
    public static Encoding TextOf(int codePage) => codePage switch
    {
        65001 => new UTF8Encoding(false),
        _ => Known(codePage) ?? CodePagesEncodingProvider.Instance.GetEncoding(1252)!,
    };

    static Encoding? Known(int codePage)
    {
        try
        {
            return codePage <= 0 ? null : CodePagesEncodingProvider.Instance.GetEncoding(codePage);
        }
        catch (Exception e) when (e is ArgumentException or NotSupportedException)
        {
            return null;
        }
    }

    /// <summary>Whether texts can be kept by a code page.</summary>
    public static bool Knows(int codePage) => codePage == 65001 || Known(codePage) != null;

    public static VbaDirectory Read(byte[] data)
    {
        var directory = new VbaDirectory();
        var bytes = new VbaBytes(data);
        // What belongs to the reference that is being read: names come before what they name.
        string? name = null, original = null;
        (string Twiddled, string? Name)? controls = null;
        Module? module = null;
        while (true)
        {
            var id = bytes.Word();
            var size = bytes.Long();
            // The record of the version alone has six bytes behind a number that says four.
            var record = new VbaBytes(bytes.Next(id == 0x0009 ? 6 : size).ToArray());
            switch (id)
            {
                case 0x0001: directory.Platform = record.Long(); break;
                case 0x004A: directory.Compatibility = record.Long(); break;
                case 0x0002: directory.Language = record.Long(); break;
                case 0x0014: directory.CallLanguage = record.Long(); break;
                case 0x0003: directory.CodePage = record.Word(); break;
                case 0x0004: directory.Name = Text(record.Rest()); break;
                case 0x0005: directory.Description = Text(record.Rest()); break;
                case 0x0040: directory.Description = Wide(record.Rest(), directory.Description); break;
                case 0x0006: directory.HelpFile = Text(record.Rest()); break;
                case 0x0007: directory.HelpContext = record.Long(); break;
                case 0x0008: directory.Flags = record.Long(); break;
                case 0x0009: (directory.Major, directory.Minor) = (record.Long(), record.Word()); break;
                case 0x000C: directory.Constants = Text(record.Rest()); break;
                case 0x003C: directory.Constants = Wide(record.Rest(), directory.Constants); break;

                case 0x0016 when controls is { } open: controls = open with { Name = Text(record.Rest()) }; break;
                case 0x003E when controls is { } open: controls = open with { Name = Wide(record.Rest(), open.Name ?? "") }; break;
                case 0x0016: name = Text(record.Rest()); break;
                case 0x003E: name = Wide(record.Rest(), name ?? ""); break;
                case 0x000D: Add(new VbaReference(name ?? "", Text(record.Counted()))); break;
                case 0x000E:
                    var (path, relative) = (Text(record.Counted()), Text(record.Counted()));
                    Add(new VbaReference(name ?? "", path) { Kind = VbaReferenceKind.Project, RelativeId = relative, ProjectVersion = ((int)record.Long(), record.Word()) });
                    break;
                case 0x0033: original = Text(record.Rest()); break;
                case 0x002F: controls = (Text(record.Counted()), null); break;
                case 0x0030:
                    var extended = Text(record.Counted());
                    record.Next(6);
                    Add(new VbaReference(name ?? controls?.Name ?? "", original ?? extended)
                    {
                        Kind = VbaReferenceKind.Controls,
                        Extended = new VbaReference.ExtendedLibrary(controls?.Twiddled ?? NoLibrary, controls?.Name, extended, record.Guid(), record.Long(), original != null),
                    });
                    break;

                case 0x0019: directory.Modules.Add(module = new Module { Name = Text(record.Rest()) }); break;
                case 0x0047 when module != null: module.Name = Wide(record.Rest(), module.Name); break;
                case 0x001A when module != null: module.Stream = Text(record.Rest()); break;
                case 0x0032 when module != null: module.Stream = Wide(record.Rest(), module.Stream); break;
                case 0x001C when module != null: module.Description = Text(record.Rest()); break;
                case 0x0048 when module != null: module.Description = Wide(record.Rest(), module.Description); break;
                case 0x0031 when module != null: module.Offset = record.Long(); break;
                case 0x001E when module != null: module.HelpContext = record.Long(); break;
                case 0x0021 when module != null: module.Procedures = true; break;
                case 0x0025 when module != null: module.ReadOnly = true; break;
                case 0x0028 when module != null: module.Private = true; break;
                case 0x002B: module = null; break;
                case 0x0010: return directory;
            }
        }

        void Add(VbaReference reference)
        {
            directory.References.Add(reference);
            (name, original, controls) = (null, null, null);
        }
        // By the code page, whose record comes before all texts.
        string Text(ReadOnlySpan<byte> text) => directory.Encoding.GetString(text.IndexOf((byte)0) is >= 0 and var end ? text[..end] : text);

        // The same text in Unicode, which has every sign of it.
        static string Wide(ReadOnlySpan<byte> bytes, string narrow)
        {
            var text = Encoding.Unicode.GetString(bytes[..(bytes.Length & ~1)]);
            if (text.IndexOf('\0') is >= 0 and var end)
                text = text[..end];
            return text.Length > 0 ? text : narrow;
        }
    }

    /// <summary>The library in between that a reference to controls names no more.</summary>
    const string NoLibrary = @"*\G{00000000-0000-0000-0000-000000000000}#0.0#0##";

    public byte[] Write()
    {
        var (output, encoding) = (new VbaRecords(), Encoding);
        output.Record(0x0001, Platform);
        if (Compatibility is { } compatibility)
            output.Record(0x004A, compatibility);
        output.Record(0x0002, Language);
        output.Record(0x0014, CallLanguage);
        output.Short(0x0003, CodePage);
        output.Record(0x0004, encoding.GetBytes(Name));
        output.Text(0x0005, 0x0040, Description, encoding);
        output.Record(0x0006, encoding.GetBytes(HelpFile));
        output.Record(0x003D, encoding.GetBytes(HelpFile));
        output.Record(0x0007, HelpContext);
        output.Record(0x0008, Flags);
        output.Word(0x0009);
        output.Long(4);
        output.Long(Major);
        output.Word(Minor);
        output.Text(0x000C, 0x003C, Constants, encoding);

        foreach (var reference in References)
        {
            if (reference.Name.Length > 0)
                output.Text(0x0016, 0x003E, reference.Name, encoding);
            var id = encoding.GetBytes(reference.Id);
            switch (reference.Kind)
            {
                case VbaReferenceKind.Project:
                    var relative = encoding.GetBytes(reference.RelativeId);
                    output.Word(0x000E);
                    output.Long((uint)(id.Length + relative.Length + 14));
                    output.Counted(id);
                    output.Counted(relative);
                    output.Long((uint)reference.ProjectVersion.Major);
                    output.Word(reference.ProjectVersion.Minor);
                    break;
                case VbaReferenceKind.Controls when reference.Extended is { } extended:
                    if (extended.Original)
                        output.Record(0x0033, id);
                    var between = encoding.GetBytes(extended.Twiddled);
                    output.Word(0x002F);
                    output.Long((uint)between.Length + 10);
                    output.Counted(between);
                    output.Bytes(new byte[6]);
                    if (extended.Name is { } name)
                        output.Text(0x0016, 0x003E, name, encoding);
                    var second = encoding.GetBytes(extended.Id);
                    output.Word(0x0030);
                    output.Long((uint)second.Length + 30);
                    output.Counted(second);
                    output.Bytes(new byte[6]);
                    output.Bytes(extended.Source.ToByteArray());
                    output.Long(extended.Cookie);
                    break;
                default:
                    output.Word(0x000D);
                    output.Long((uint)id.Length + 10);
                    output.Counted(id);
                    output.Bytes(new byte[6]);
                    break;
            }
        }

        output.Short(0x000F, Modules.Count);
        output.Short(0x0013, 0xFFFF);
        foreach (var module in Modules)
        {
            output.Text(0x0019, 0x0047, module.Name, encoding);
            output.Text(0x001A, 0x0032, module.Stream, encoding);
            output.Text(0x001C, 0x0048, module.Description, encoding);
            output.Record(0x0031, module.Offset);
            output.Record(0x001E, module.HelpContext);
            output.Short(0x002C, 0xFFFF);
            output.Record(module.Procedures ? 0x0021 : 0x0022, []);
            if (module.ReadOnly)
                output.Record(0x0025, []);
            if (module.Private)
                output.Record(0x0028, []);
            output.Record(0x002B, []);
        }
        output.Record(0x0010, []);
        return output.ToArray();
    }
}
