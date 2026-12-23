using System.Globalization;
using System.Text;
using FreeSlate.Opc;
using FreeSlate.Vba.Storage;

namespace FreeSlate.Vba;

// Projects as files keep them ([MS-OVBA]): vbaProject.bin in the workbooks, documents and decks of today, a storage of its own in
// those of Office 97 to 2003.
public sealed partial class VbaProject
{
    /// <summary>How many bytes the text of a project may be at most; Office's editor takes modules of 65,534 lines.</summary>
    const int MostText = 1 << 27;

    /// <summary>What the project was read from; null for one made anew.</summary>
    Origin? origin;

    int codePage = 1252;

    sealed record Origin(CompoundStorage Storage, VbaDirectory Directory, VbaText Text, Kept Kept, Dictionary<VbaModule, (string Stream, byte[] Packed)> Texts)
    {
        public byte[]? File { get; init; }
    }

    /// <summary>The identifier of the project, new for every one; one with a password has none.</summary>
    string id = System.Guid.NewGuid().ToString("B").ToUpperInvariant();

    /// <summary>The help file whose topics the project, its modules and their members name.</summary>
    public string HelpFile { get; set; } = "";

    /// <summary>The topic of the help file about the project; 0 for none.</summary>
    public int HelpContextId { get; set; }

    /// <summary>
    /// The code page in which the file keeps the project's texts: 1252 for Western European ones, 1251 for Cyrillic, 932 for Japanese.
    /// Like Office's editor the project can hold only what its code page knows: other signs become question marks when it is written. Excel reads the
    /// texts by the code page of the Windows it runs on, whatever the project says, and saves them in that one (measured).
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">There is no such code page.</exception>
    public int CodePage
    {
        get => codePage;
        set => codePage = VbaDirectory.Knows(value) ? value : throw new ArgumentOutOfRangeException(nameof(value), value, "There is no such code page.");
    }

    /// <summary>
    /// Reads a project: the part vbaProject.bin of a workbook, document or deck, or the whole file of a workbook or document of Office 97 to 2003 that has one.
    /// Also one that is protected can be read: the file does not hide its code (see <see cref="IsLocked"/>).
    /// </summary>
    /// <exception cref="InvalidDataException">The file holds no project, or a damaged one.</exception>
    public static VbaProject Read(byte[] file)
    {
        ArgumentNullException.ThrowIfNull(file);
        var root = CompoundStorage.Read(file);
        var project = Read(Find(root) ?? throw new InvalidDataException("The file holds no project."));
        if (project.origin!.Storage == root)
            project.origin = project.origin with { File = file };
        else
            project.signed = SignaturesOf(root.Stream(PropertySet.DocumentSummaryStream));
        return project;
    }

    /// <summary>The storage of a file that holds its project: the file itself, or one with the name Excel or Word gives it.</summary>
    internal static CompoundStorage? Find(CompoundStorage root) =>
        new[] { root, root.Storage("_VBA_PROJECT_CUR"), root.Storage("Macros") }.FirstOrDefault(s => s?.Storage("VBA")?.Stream("dir") != null);

    /// <summary>Reads a project from the storage that holds it.</summary>
    internal static VbaProject Read(CompoundStorage storage)
    {
        var code = storage.Storage("VBA");
        var directory = VbaDirectory.Read(VbaCompression.Expand(code?.Stream("dir") ?? throw new InvalidDataException("The project has no directory."), 0, MostText));
        var text = VbaText.Read(directory.Encoding.GetString(storage.Stream("PROJECT") ?? []));
        var project = new VbaProject
        {
            name = directory.Name, Description = text.Description ?? directory.Description, Constants = directory.Constants, HelpFile = text.HelpFile ?? directory.HelpFile, HelpContextId = (int)directory.HelpContext, codePage = directory.CodePage, id = text.Id,
        };
        project.references.AddRange(directory.References);
        project.TakeProtection(text);

        var texts = new Dictionary<VbaModule, (string, byte[])>();
        var kinds = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (kind, name, _) in text.Items)
            kinds.TryAdd(name, kind);
        var left = MostText;
        foreach (var entry in directory.Modules)
        {
            var stream = entry.Stream.Length > 0 ? entry.Stream : entry.Name;
            var bytes = code.Stream(stream) ?? throw new InvalidDataException($"The project has no text for its module {entry.Name}.");
            var source = VbaCompression.Expand(bytes, entry.Offset <= int.MaxValue ? (int)entry.Offset : -1, left);
            left -= source.Length;
            var (lines, shown) = VbaSource.Split(directory.Encoding.GetString(source).TrimEnd('\0'));
            var designer = storage.Storage(stream);
            var kind = entry.Procedures ? VbaModuleKind.Standard : kinds.GetValueOrDefault(entry.Name) switch
            {
                "Document" => VbaModuleKind.Document,
                "BaseClass" => VbaModuleKind.Form,
                "Class" => VbaModuleKind.Class,
                _ => designer != null ? VbaModuleKind.Form : VbaModuleKind.Class,
            };
            if (project[entry.Name] != null)
                throw new InvalidDataException($"The project has two modules {entry.Name}.");
            var module = new VbaModule(project, kind, entry.Name, shown) { IsReadOnly = entry.ReadOnly, Designer = kind == VbaModuleKind.Form ? designer : null };
            module.Take(lines);
            if (entry.Description.Length > 0)
                module.Description = entry.Description;
            if (entry.HelpContext != 0)
                module.HelpContextId = (int)entry.HelpContext;
            project.modules.Add(module);
            texts[module] = (stream, bytes[(int)entry.Offset..]);
        }
        project.origin = new Origin(storage, directory, text, project.Take(null), texts);
        return project;
    }

    /// <summary>Whether the project holds anything else than what it was read from; so does one made anew.</summary>
    public bool IsChanged => origin == null || Take(origin.Kept) != origin.Kept;

    /// <summary>
    /// The project as a file: the part vbaProject.bin of a workbook, document or deck. One that nobody changed comes out byte for byte as it
    /// went in; of a changed one the compiled form is left out, and Office compiles it anew.
    /// </summary>
    public byte[] ToArray() => !IsChanged && origin!.File is { } file ? (byte[])file.Clone() : ToStorage().ToArray();

    /// <summary>The storage that holds the project, for files that keep it among others.</summary>
    internal CompoundStorage ToStorage()
    {
        var now = Take(origin?.Kept);
        if (origin != null && now == origin.Kept)
            return origin.Storage;
        var directory = new VbaDirectory();
        var text = new VbaText();
        if (origin != null)
        {
            var had = origin.Directory;
            (directory.Platform, directory.Compatibility, directory.Language, directory.CallLanguage, directory.Flags, directory.Major, directory.Minor) =
                (had.Platform, had.Compatibility, had.Language, had.CallLanguage, had.Flags, had.Major, had.Minor + 1 & 0xFFFF);
            (text.Program, text.Compatible) = (origin.Text.Program, origin.Text.Compatible);
            text.Extenders.Clear();
            text.Extenders.AddRange(origin.Text.Extenders);
        }
        (directory.CodePage, directory.Name, directory.Description, directory.HelpFile, directory.HelpContext, directory.Constants) = (codePage, Name, Description, HelpFile, (uint)HelpContextId, Constants);
        directory.References.AddRange(references);
        var encoding = directory.Encoding;

        var root = new CompoundStorage();
        var code = new CompoundStorage("VBA");
        // What else the file holds stays: licences of controls, and what programs we do not know put there.
        if (origin?.Storage is { } old)
        {
            (root.ClassId, root.State, root.Modified) = (old.ClassId, old.State, old.Modified);
            if (old.Storage("VBA") is { } was)
                (code.Created, code.Modified) = (was.Created, was.Modified);
            foreach (var (name, data) in old.Streams)
            {
                if (!name.Equals("PROJECT", StringComparison.OrdinalIgnoreCase) && !name.Equals("PROJECTwm", StringComparison.OrdinalIgnoreCase))
                    root.Set(name, data);
            }
            foreach (var storage in old.Storages)
            {
                if (!storage.Name.Equals("VBA", StringComparison.OrdinalIgnoreCase) && !origin.Texts.Any(t => t.Key.Kind == VbaModuleKind.Form && t.Value.Stream.Equals(storage.Name, StringComparison.OrdinalIgnoreCase)))
                    root.Add(storage);
            }
        }
        root.Add(code);

        var names = new VbaRecords();
        foreach (var kept in now.Modules)
        {
            var (module, stream, packed) = (kept.Module, kept.Name, default(byte[]));
            if (origin != null && origin.Texts.TryGetValue(module, out var had) && origin.Kept.Modules.Find(m => m.Module == module) is { } before && before.Name == kept.Name)
            {
                // The text of a module nobody changed stays as it is, also where its code page has no signs for some of its bytes.
                stream = had.Stream;
                if (before.SameText(kept) && codePage == origin.Kept.CodePage)
                    packed = had.Packed;
            }
            code.Set(stream, packed ?? VbaCompression.Compress(encoding.GetBytes(module.Source())));
            directory.Modules.Add(new VbaDirectory.Module
            {
                Name = kept.Name, Stream = stream, Description = kept.Description, HelpContext = (uint)kept.HelpContextId, Procedures = module.Kind == VbaModuleKind.Standard, ReadOnly = kept.IsReadOnly,
                Private = module.Kind is VbaModuleKind.Class or VbaModuleKind.Form && !kept.IsExposed,
            });
            if (kept.Designer is { } designer)
                root.Add(VbaFrame.Named(designer, stream, kept.Name, encoding));
            names.Bytes([.. encoding.GetBytes(kept.Name), 0, .. Encoding.Unicode.GetBytes(kept.Name), 0, 0]);
        }
        names.Word(0);
        // The compiled form of a project says which version of Office wrote it; this says that there is none.
        code.Set("_VBA_PROJECT", [0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x00, 0x00]);
        code.Set("dir", VbaCompression.Compress(directory.Write()));

        // The text lists the modules in the order it had, new ones at its end.
        (text.Id, text.Name, text.Description, text.HelpFile, text.HelpContext) = (id, Name, Description, HelpFile, HelpContextId.ToString(CultureInfo.InvariantCulture));
        var order = origin?.Text.Items.Select(i => i.Name).ToList() ?? [];
        foreach (var kept in now.Modules.OrderBy(m => order.FindIndex(o => o.Equals(m.Name, StringComparison.OrdinalIgnoreCase)) is >= 0 and var at ? at : int.MaxValue))
        {
            var had = origin?.Text.Items.Find(i => i.Name.Equals(kept.Name, StringComparison.OrdinalIgnoreCase));
            text.Items.Add(kept.Module.Kind switch
            {
                VbaModuleKind.Document => ("Document", kept.Name, had is { Kind: "Document" } ? had.Value.Behind : "/&H00000000"),
                VbaModuleKind.Form => ("BaseClass", kept.Name, ""),
                VbaModuleKind.Class => ("Class", kept.Name, ""),
                _ => ("Module", kept.Name, ""),
            });
            if (origin?.Text.Windows.GetValueOrDefault(kept.Name) is { } window)
                text.Windows[kept.Name] = window;
        }
        PutProtection(text);
        root.Set("PROJECT", encoding.GetBytes(text.Write()));
        root.Set("PROJECTwm", names.ToArray());
        return root;
    }
}
