using System.Globalization;
using System.Text;
using FreeSlate.Opc;
using FreeSlate.Vba.Storage;

namespace FreeSlate.Vba;

/// <summary>A module as the file Office's editor makes of it when it exports one.</summary>
/// <param name="Name">The name of the file: that of the module with ".bas" for procedures, ".cls" for classes and the modules of documents, ".frm" for dialogs.</param>
/// <param name="Content">The text, by the code page of the project.</param>
/// <param name="Binary">For a dialog the second file, of the same name with ".frx", which holds its controls; null for the others.</param>
public sealed record VbaModuleFile(string Name, byte[] Content, byte[]? Binary = null);

public sealed partial class VbaModule
{
    /// <summary>
    /// The module as Office's editor exports it: its text with the lines the editor does not show, in the code page of the project, and for a
    /// dialog a second file with its controls.
    /// </summary>
    public VbaModuleFile Export()
    {
        var text = new StringBuilder();
        byte[]? binary = null;
        switch (Kind)
        {
            case VbaModuleKind.Class or VbaModuleKind.Document:
                text.Append("VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\nEND\r\n");
                break;
            case VbaModuleKind.Form when Designer is { } designer:
                var frame = VbaFrame.Read(designer, Name, Project.Encoding);
                text.Append(frame.Write(VbaFrame.BinaryLine(Name + ".frx")));
                binary = VbaFrame.Pack(designer);
                break;
        }
        // The class it is derived from and what the program may do with it are the project's matter.
        text.Append(Source(says => says is not (Base or Derived or Customizable)));
        return new VbaModuleFile(Name + (Kind switch { VbaModuleKind.Standard => ".bas", VbaModuleKind.Form => ".frm", _ => ".cls" }), Project.Encoding.GetBytes(text.ToString()), binary);
    }

    /// <summary>Exports the module as Office's editor does, to a file, and for a dialog a second one beside it that ends with ".frx".</summary>
    public void Export(string path)
    {
        var file = Export();
        var binary = Path.ChangeExtension(path, ".frx");
        if (file.Binary != null)
        {
            // The text names the file beside it.
            File.WriteAllBytes(binary, file.Binary);
            file = file with { Content = Project.Encoding.GetBytes(Project.Encoding.GetString(file.Content).Replace($"\"{Name}.frx\":", $"\"{Path.GetFileName(binary)}\":", StringComparison.Ordinal)) };
        }
        File.WriteAllBytes(path, file.Content);
    }
}

public sealed partial class VbaProject
{
    internal Encoding Encoding => VbaDirectory.TextOf(codePage);

    /// <summary>
    /// Adds the module of a file that Office's editor exported, or that somebody wrote (.bas, .cls, .frm with its .frx). Where the project has a module
    /// of the name it gets a number behind it, as in the editor ("Module11"). The file of a sheet's module gives a class of its own: only a
    /// sheet has a module of a document.
    /// </summary>
    /// <exception cref="InvalidDataException">The file of a dialog is damaged, or its second one is missing.</exception>
    public VbaModule Import(VbaModuleFile file)
    {
        ArgumentNullException.ThrowIfNull(file);
        var text = Encoding.GetString(file.Content);
        var extension = Path.GetExtension(file.Name).ToLowerInvariant();
        var (kind, frame, start) = Head(text);
        if (kind == null)
            kind = extension == ".cls" ? VbaModuleKind.Class : VbaModuleKind.Standard;
        var (lines, code) = VbaSource.Split(text[start..]);
        var name = lines.Find(l => l.Member.Length == 0 && Same(l.Name, "VB_Name")) is { Name: not null } line ? VbaSource.Unquoted(line.Value) : Path.GetFileNameWithoutExtension(file.Name);
        CompoundStorage? designer = null;
        if (kind == VbaModuleKind.Form)
            designer = VbaFrame.Unpack(file.Binary ?? throw new InvalidDataException($"The dialog {name} comes without the file of its controls (.frx)."), frame!, Encoding);
        if (!IsName(name, LongestModule, Encoding))
            throw new InvalidOperationException($"'{name}' cannot be the name of a module.");
        if (IsTaken(name, null))
            name = FreeName(name.Length > LongestModule - 7 ? name[..(LongestModule - 7)] : name, _ => false);

        var module = Add(kind.Value, name, code);
        var derived = module.Head.ToList();
        module.Take(lines);
        module.Head.RemoveAll(h => derived.Exists(d => d.Name == h.Name));
        module.Head.InsertRange(0, derived);
        module.Designer = designer;
        if (kind == VbaModuleKind.Form)
            RefersToForms();
        return module;
    }

    /// <summary>Adds the module of a file (see <see cref="Import(VbaModuleFile)"/>), the controls of a dialog from the file beside it that ends with ".frx".</summary>
    public VbaModule Import(string path)
    {
        var binary = Path.ChangeExtension(path, ".frx");
        var dialog = Path.GetExtension(path).Equals(".frm", StringComparison.OrdinalIgnoreCase) && File.Exists(binary);
        return Import(new VbaModuleFile(Path.GetFileName(path), File.ReadAllBytes(path), dialog ? File.ReadAllBytes(binary) : null));
    }

    /// <summary>What stands before the text of a module in its file: for a class its version, for a dialog its frame.</summary>
    static (VbaModuleKind? Kind, string? Frame, int Start) Head(string text)
    {
        const string Version = "VERSION ";
        if (!text.StartsWith(Version, StringComparison.OrdinalIgnoreCase))
            return (null, null, 0);
        var (depth, at) = (0, 0);
        while (at < text.Length)
        {
            var end = text.IndexOf('\n', at);
            end = end < 0 ? text.Length : end + 1;
            var line = text.AsSpan(at, end - at).Trim();
            at = end;
            if (line.StartsWith("Begin", StringComparison.OrdinalIgnoreCase) && (line.Length == 5 || line[5] == ' '))
                depth++;
            else if (line.Equals("End", StringComparison.OrdinalIgnoreCase) && --depth <= 0)
                break;
        }
        var head = text[..at];
        return head.AsSpan(0, head.AsSpan().IndexOfAny("\r\n") is >= 0 and var first ? first : head.Length).TrimEnd().EndsWith("CLASS", StringComparison.OrdinalIgnoreCase)
            ? (VbaModuleKind.Class, null, at)
            : (VbaModuleKind.Form, head, at);
    }

    /// <summary>Dialogs come from a library of their own, which the project refers to as soon as it has one.</summary>
    internal void RefersToForms()
    {
        if (!references.Exists(r => r.Library == VbaReference.Forms || r.Extended?.Source == VbaReference.Forms || Same(r.Name, "MSForms")))
            references.Add(VbaReference.To("MSForms", VbaReference.Forms, 2, 0, "Microsoft Forms 2.0 Object Library"));
    }
}

/// <summary>
/// The frame of a dialog, its window: the stream "VBFrame" of its storage ([MS-OVBA] 2.3.5), a text like that of the file the editor exports.
/// </summary>
sealed class VbaFrame
{
    public const string Stream = "\u0003VBFrame", Class = "{C62A69F0-16DC-11CE-9E98-00AA00574A4F}";

    /// <summary>
    /// How many bytes stand before the compound file with the controls in a .frx file. What Office writes there is told nowhere: reading takes the compound
    /// file wherever it begins, writing gives the length and the class of the dialog. Whether Office's editor takes such a file was not tried.
    /// </summary>
    const int Head = 24;

    static ReadOnlySpan<byte> Compound => [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

    public string Name = "";

    /// <summary>The properties in their order, each as it stands in the text ("1  'CenterOwner").</summary>
    public readonly List<(string Name, string Value)> Values = [];

    /// <summary>The value of a property without the comment behind it.</summary>
    public string? this[string name]
    {
        get => Values.Find(v => v.Name.Equals(name, StringComparison.OrdinalIgnoreCase)).Value is { } value ? Bare(value) : null;
        set
        {
            var at = Values.FindIndex(v => v.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
            if (value == null)
            {
                if (at >= 0)
                    Values.RemoveAt(at);
            }
            else if (at >= 0)
            {
                if (Bare(Values[at].Value) != value)
                    Values[at] = (Values[at].Name, value);
            }
            else
            {
                at = Values.FindIndex(v => string.Compare(v.Name, name, StringComparison.OrdinalIgnoreCase) > 0);
                Values.Insert(at < 0 ? Values.Count : at, (name, value));
            }
        }
    }

    static string Bare(string value)
    {
        if (value.StartsWith('"'))
            return value;
        var comment = value.IndexOf('\'');
        return (comment < 0 ? value : value[..comment]).Trim();
    }

    /// <summary>The frame of a designer's storage; an empty one where it has none.</summary>
    public static VbaFrame Read(CompoundStorage designer, string name, Encoding encoding) =>
        designer.Stream(Stream) is { } text ? Read(encoding.GetString(text)) : new VbaFrame { Name = name };

    /// <summary>A designer's storage under the name of its module, which its frame says too.</summary>
    public static CompoundStorage Named(CompoundStorage designer, string storage, string module, Encoding encoding)
    {
        var frame = Read(designer, module, encoding);
        if (designer.Name == storage && frame.Name == module)
            return designer;
        var copy = designer.As(storage);
        if (frame.Name != module)
        {
            frame.Name = module;
            copy.Set(Stream, encoding.GetBytes(frame.Write()));
        }
        return copy;
    }

    public static VbaFrame Read(string text)
    {
        var frame = new VbaFrame();
        foreach (var raw in text.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries))
        {
            var line = raw.Trim();
            if (line.StartsWith("Begin ", StringComparison.OrdinalIgnoreCase))
            {
                frame.Name = line[(line.LastIndexOf(' ') + 1)..];
                continue;
            }
            var equals = line.IndexOf('=');
            if (equals > 0)
                frame.Values.Add((line[..equals].Trim(), line[(equals + 1)..].Trim()));
        }
        return frame;
    }

    /// <summary>The line that says where the controls of an exported dialog are.</summary>
    public static (string Name, string Value) BinaryLine(string file) => ("OleObjectBlob", $"\"{file}\":0000");

    /// <summary>The text, with one line more at its place among the properties where one is given.</summary>
    public string Write((string Name, string Value)? more = null)
    {
        var values = Values.Where(v => !v.Name.Equals("OleObjectBlob", StringComparison.OrdinalIgnoreCase)).ToList();
        if (more is { } line)
        {
            var at = values.FindIndex(v => string.Compare(v.Name, line.Name, StringComparison.OrdinalIgnoreCase) > 0);
            values.Insert(at < 0 ? values.Count : at, line);
        }
        var text = new StringBuilder($"VERSION 5.00\r\nBegin {Class} {Name} \r\n");
        foreach (var (name, value) in values)
            text.Append(CultureInfo.InvariantCulture, $"   {name,-15} =   {value}\r\n");
        return text.Append("End\r\n").ToString();
    }

    /// <summary>The storage of a designer as the second file of an exported dialog, without the frame, which is the first one's.</summary>
    public static byte[] Pack(CompoundStorage designer)
    {
        var copy = designer.As(CompoundStorage.RootName);
        copy.Remove(Stream);
        copy.ClassId = new Guid(Class);
        var file = copy.ToArray();
        var output = new byte[Head + file.Length];
        BitConverter.TryWriteBytes(output, Head + file.Length - 4);
        copy.ClassId.TryWriteBytes(output.AsSpan(4));
        BitConverter.TryWriteBytes(output.AsSpan(20), file.Length);
        file.CopyTo(output.AsSpan(Head));
        return output;
    }

    /// <summary>The storage of a designer out of the second file of an exported dialog, with the frame of the first.</summary>
    public static CompoundStorage Unpack(byte[] binary, string text, Encoding encoding)
    {
        var frame = Read(text);
        var offset = frame["OleObjectBlob"] is { } where && where.LastIndexOf(':') is >= 0 and var colon
                     && int.TryParse(where.AsSpan(colon + 1), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var at) && at >= 0 && at < binary.Length ? at : 0;
        var start = binary.AsSpan(offset).IndexOf(Compound);
        if (start < 0)
            throw new InvalidDataException("The file of the dialog's controls (.frx) holds none.");
        var designer = CompoundStorage.Read(binary[(offset + start)..]);
        designer.ClassId = Guid.Empty;
        designer.Set(Stream, encoding.GetBytes(frame.Write()));
        return designer;
    }
}
