using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate;

// The macros of a workbook: its project in Visual Basic, and which of its modules stands behind which sheet.
public sealed partial class Workbook
{
    const string ProjectType = "http://schemas.microsoft.com/office/2006/relationships/vbaProject", ProjectContent = "application/vnd.ms-office.vbaProject",
        Plain = "application/vnd.openxmlformats-officedocument.spreadsheetml.", Enabled = "application/vnd.ms-excel.";

    /// <summary>The classes Excel has for the workbook, a worksheet and a chart sheet, from which their modules are derived.</summary>
    const string OfWorkbook = "{00020819-0000-0000-C000-000000000046}", OfWorksheet = "{00020820-0000-0000-C000-000000000046}", OfChart = "{00020821-0000-0000-C000-000000000046}";

    /// <summary>The project of the file, once somebody asked for it, and what the workbook has instead where it was given one or lost its own.</summary>
    VbaProject? fileMacros, ownMacros;

    bool macrosRead, macrosOwn;

    /// <summary>The application the workbook is open in, where macros find it; null before it was opened in one.</summary>
    internal ExcelApplication? Application { get; set; }

    /// <summary>The part of the file that holds its project; null where it has none.</summary>
    string? MacrosPart => Package.FirstRelationship(part, "vbaProject") is { External: false } project && Package.Exists(project.Target) ? project.Target : null;

    /// <summary>
    /// The workbook's macros: its project in Visual Basic for Applications; null where it has none (<see cref="AddMacros"/> begins one).
    /// The project is read when it is first asked for, and saved byte for byte as it was until something in it is changed. The modules
    /// behind the sheets go with these: the copy of a sheet has a copy of its code, a sheet that is deleted takes its code along.
    /// </summary>
    /// <exception cref="InvalidDataException">The file's project is damaged. The workbook keeps it as it is.</exception>
    public VbaProject? Macros
    {
        get
        {
            if (macrosOwn)
                return ownMacros;
            if (!macrosRead)
            {
                fileMacros = MacrosPart is { } name ? VbaProject.Read(Package, name) : null;
                if (fileMacros != null)
                    (fileMacros.Documents, fileMacros.Runner) = (new MacroDocuments(this), new ExcelApplication.Runner(this));
                macrosRead = true;
            }
            return fileMacros;
        }
    }

    /// <summary>The part of the project was given another content: it is read anew.</summary>
    void RenewMacros() => (macrosRead, fileMacros, macrosOwn, ownMacros) = (false, null, false, null);

    /// <summary>The macros for commands that go on without them where the project is damaged.</summary>
    VbaProject? SoundMacros
    {
        get
        {
            try
            {
                return Macros;
            }
            catch (InvalidDataException)
            {
                return null;
            }
        }
    }

    /// <summary>
    /// Gives a workbook without macros a project, with a module behind the workbook and each of its sheets, named as Excel names them
    /// ("ThisWorkbook", "Sheet1") unless they have code names already. In a workbook with macros the sheets without a module get theirs:
    /// Excel makes it for a sheet that was added when its editor is opened. Files of kinds without macros (.xlsx) are saved without the project.
    /// </summary>
    public VbaProject AddMacros()
    {
        var project = Macros;
        if (project == null)
        {
            project = new VbaProject { CodePage = MacroCodePage(), Documents = new MacroDocuments(this), Runner = new ExcelApplication.Runner(this) };
            // The libraries every project of Excel's refers to beside those of the language and of Excel.
            project.AddReference(VbaReference.To("stdole", new Guid("00020430-0000-0000-C000-000000000046"), 2, 0, "OLE Automation"));
            project.AddReference(VbaReference.To("Office", new Guid("2DF8D04C-5BFA-101B-BDE5-00AA0044DE52"), 2, 0, "Microsoft Office Object Library"));
            (macrosOwn, ownMacros) = (true, project);
        }
        if (Module == null)
        {
            var name = CodeName is { } had && project.CanBeNamed(had) ? had : project.FreeName(German ? "DieseArbeitsmappe" : "ThisWorkbook", NameTaken, alone: true);
            project.Add(VbaModuleKind.Document, name).Derive(OfWorkbook);
            SetCodeName(name);
        }
        foreach (var sheet in sheets.Where(s => s.Part != null && s.Kind is SheetKind.Worksheet or SheetKind.Chart && s.Module == null))
        {
            var chart = sheet.Kind == SheetKind.Chart;
            var name = sheet.CodeName is { } had && project.CanBeNamed(had) ? had : project.FreeName(chart ? German ? "Diagramm" : "Chart" : SheetWord(), NameTaken);
            project.Add(VbaModuleKind.Document, name).Derive(chart ? OfChart : OfWorksheet);
            sheet.SetCodeName(name);
        }
        return project;

        bool NameTaken(string name) => Same(name, CodeName) || sheets.Exists(s => Same(name, s.CodeName));
    }

    /// <summary>Takes the macros out of the workbook, all of them. The sheets keep their code names, as they do in a file of a kind without macros.</summary>
    public void RemoveMacros() => (macrosOwn, ownMacros) = (true, null);

    bool German => Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase);

    static bool Same(string? a, string? b) => a != null && string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    /// <summary>The code page in which the Windows of a language keeps texts, as Excel takes it for a new project.</summary>
    int MacroCodePage() => Culture.Name.Split('-')[0].ToLowerInvariant() switch
    {
        "cs" or "hr" or "hu" or "pl" or "ro" or "sk" or "sl" or "sq" or "bs" => 1250,
        "be" or "bg" or "kk" or "ky" or "mk" or "mn" or "ru" or "sr" or "tg" or "tt" or "uk" => 1251,
        "el" => 1253,
        "az" or "tr" or "uz" => 1254,
        "he" or "yi" => 1255,
        "ar" or "fa" or "ur" or "ps" or "sd" or "ug" => 1256,
        "et" or "lt" or "lv" => 1257,
        "vi" => 1258,
        "th" => 874,
        "ja" => 932,
        "ko" => 949,
        "zh" => Culture.Name.Contains("Hant", StringComparison.OrdinalIgnoreCase) || Culture.Name.EndsWith("TW", StringComparison.OrdinalIgnoreCase) || Culture.Name.EndsWith("HK", StringComparison.OrdinalIgnoreCase)
            || Culture.Name.EndsWith("MO", StringComparison.OrdinalIgnoreCase) ? 950 : 936,
        _ => 1252,
    };

    /// <summary>
    /// The name macros call the workbook by, mostly "ThisWorkbook"; null where the file gives none. It is the name of the module behind
    /// the workbook: the two change together.
    /// </summary>
    /// <exception cref="InvalidOperationException">It is no name for a module, or something else has it.</exception>
    public string? CodeName
    {
        get => (string?)markup.Root!.Element(markup.Root.Name.Namespace + "workbookPr")?.Attribute("codeName");
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            if (value == CodeName)
                return;
            if (Module is { } module)
            {
                module.Name = value;
                return;
            }
            CheckCodeName(value, null);
            SetCodeName(value);
        }
    }

    /// <summary>The module behind the workbook, which holds what runs when it is opened or saved; null where it has none.</summary>
    public VbaModule? Module => ModuleOf(CodeName);

    internal VbaModule? ModuleOf(string? codeName) => codeName != null && Macros?[codeName] is { Kind: VbaModuleKind.Document } module ? module : null;

    void SetCodeName(string name)
    {
        var root = markup.Root!;
        var main = root.Name.Namespace;
        var properties = root.Element(main + "workbookPr");
        if (properties == null)
        {
            // The schema's place: behind the version of the file and what recommends to open it for reading.
            properties = new XElement(main + "workbookPr");
            if ((root.Element(main + "fileSharing") ?? root.Element(main + "fileVersion")) is { } before)
                before.AddAfterSelf(properties);
            else
                root.AddFirst(properties);
        }
        properties.SetAttributeValue("codeName", name);
        partChanged = true;
    }

    /// <summary>Refuses a name no module can have, and one that something else has, for a sheet or the workbook itself (null) where it has no module.</summary>
    internal void CheckCodeName(string name, Worksheet? sheet)
    {
        if (SoundMacros is { } project)
            project.Checked(name, null);
        else if (!VbaProject.IsName(name))
            throw new InvalidOperationException($"'{name}' cannot be a code name: it has to begin with a letter, to hold letters, digits and underscores alone, 31 at most, and to be no word of the language.");
        if (sheet != null && Same(name, CodeName) || sheets.Exists(s => s != sheet && Same(name, s.CodeName)))
            throw new InvalidOperationException($"The workbook or a sheet of it has the code name {name} already.");
    }

    /// <summary>
    /// The code name of a copy of a sheet in this workbook (<see cref="VbaProject.NameOfCopy"/>), whose module goes along; the sheet's own where it comes
    /// from another workbook and nothing has it here. Null for a copy of a sheet without a module, which has none (measured).
    /// </summary>
    /// <exception cref="InvalidOperationException">The name would get longer than one can be: Excel does not copy the sheet either.</exception>
    string? CodeNameOfCopy(Worksheet sheet)
    {
        if (sheet.Workbook.SoundMacros == null || sheet.Module is not { } module)
            return null;
        if (SoundMacros is not { } project)
            return module.Name;
        if (sheet.Workbook != this && project.CanBeNamed(module.Name))
            return module.Name;
        return project.NameOfCopy(module.Name) ?? throw new InvalidOperationException($"The sheet {sheet.Name} cannot be copied: its code name {module.Name} is too long for one more digit.");
    }

    /// <summary>
    /// Gives the copy of a sheet its code name and the code of the sheet. A workbook without macros gets a project for it, in which there is
    /// nothing else (measured: the workbook has no module and no code name then).
    /// </summary>
    void CopyModule(Worksheet sheet, Worksheet copy, string? name)
    {
        copy.SetCodeName(name);
        if (name == null || sheet.Module is not { } module)
            return;
        if (Macros is not { } project)
        {
            project = new VbaProject { CodePage = module.Project.CodePage, Documents = new MacroDocuments(this), Runner = new ExcelApplication.Runner(this) };
            foreach (var reference in module.Project.References.Where(r => r.Name is "stdole" or "Office"))
                project.AddReference(reference);
            (macrosOwn, ownMacros) = (true, project);
        }
        project.Copy(module, name);
    }

    /// <summary>What the project asks about the workbook.</summary>
    sealed class MacroDocuments(Workbook book) : IVbaDocuments
    {
        public string Library => "Excel";

        public bool Holds(VbaModule module) => module.Kind == VbaModuleKind.Document && (Same(module.Name, book.CodeName) || book.sheets.Exists(s => Same(module.Name, s.CodeName)));

        public void Renamed(VbaModule module, string before)
        {
            if (module.Kind != VbaModuleKind.Document)
                return;
            if (Same(before, book.CodeName))
                book.SetCodeName(module.Name);
            else if (book.sheets.Find(s => Same(before, s.CodeName)) is { } sheet)
                sheet.SetCodeName(module.Name);
        }
    }

    // ---------------------------------------------------------------- saving

    /// <summary>
    /// Writes the project where it is another than the file's, takes it out where the workbook has none any more or the kind of file holds none,
    /// and makes a file that holds one of a kind that may.
    /// </summary>
    /// <param name="parts">The parts that differ from the file's.</param>
    /// <param name="wanted">Whether the file is to hold the macros.</param>
    void SaveMacros(Dictionary<string, byte[]?> parts, bool wanted)
    {
        var project = macrosOwn ? ownMacros : fileMacros;
        var there = MacrosPart;
        if (wanted)
            SaveMacroSheets(parts);
        else
            LeaveMacroSheets(parts);
        if (!wanted || macrosOwn && project == null)
        {
            if (there != null)
            {
                DropSignatures(parts, there, all: true);
                PackageParts.Remove(Package, parts, part, Package.FirstRelationship(part, "vbaProject")!);
            }
            return;
        }
        if (project is { IsChanged: true })
        {
            if (there == null)
            {
                there = PackageParts.Sibling(part, "vbaProject.bin");
                PackageParts.Add(Package, parts, part, there, "vbaProject", ProjectContent, ProjectType);
            }
            else
                DropSignatures(parts, there, all: false);
            parts[there] = project.ToArray();
            if (Package.ContentType(part) is { } type && type.StartsWith(Plain, StringComparison.OrdinalIgnoreCase))
                PackageParts.Retype(Package, parts, part, Enabled + (type.Contains("template", StringComparison.OrdinalIgnoreCase) ? "template" : "sheet") + ".macroEnabled.main+xml");
        }
    }

    /// <summary>
    /// Takes out the signatures of the project, or all parts it names. They hold for the project that was signed alone: Excel drops them where it changes, also with
    /// a sheet that has a module and is copied or deleted, and keeps them where only the workbook does, by other cells, another name of a sheet, a sheet more (measured).
    /// </summary>
    void DropSignatures(Dictionary<string, byte[]?> parts, string project, bool all)
    {
        var own = Package.Relationships(project).ToList();
        foreach (var relationship in own.Where(r => !r.External && Package.Exists(r.Target) && (all || r.Type.Contains("vbaProjectSignature", StringComparison.OrdinalIgnoreCase))).ToList())
        {
            PackageParts.Remove(Package, parts, project, relationship);
            own.Remove(relationship);
        }
        if (own.Count == 0 && Package.Exists(OpcPackage.RelationshipsPart(project)))
            parts[OpcPackage.RelationshipsPart(project)] = null;
    }

    /// <summary>The project as a storage of the name files of Excel 97 to 2003 give it ("_VBA_PROJECT_CUR"); null where the workbook has none.</summary>
    internal CompoundStorage? MacroStorage(string name = "_VBA_PROJECT_CUR")
    {
        if (SoundMacros is { } project)
            return project.ToStorage().As(name);
        try
        {
            // One that cannot be read goes along as it is.
            return !macrosOwn && MacrosPart is { } damaged ? CompoundStorage.Read(Package.ReadBytes(damaged)).As(name) : null;
        }
        catch (InvalidDataException)
        {
            return null;
        }
    }

    // ---------------------------------------------------------------- what the history keeps

    /// <summary>The macros at a moment.</summary>
    /// <param name="Own">Whether the workbook had another project than the file's, or none any more.</param>
    /// <param name="Project">The project; null for none, and while nobody asked for the file's.</param>
    /// <param name="Held">What was in it; null for what the file says.</param>
    internal sealed record MacroState(bool Own, VbaProject? Project, VbaProject.Kept? Held)
    {
        /// <summary>Whether two moments have the same macros; that somebody read them in between does not count.</summary>
        public bool Same(MacroState other) => Own == other.Own && ReferenceEquals(Held, other.Held) && (!Own || Project == other.Project);
    }

    MacroState TakeMacros(MacroState? before)
    {
        var project = macrosOwn ? ownMacros : fileMacros;
        var state = new MacroState(macrosOwn, project, project?.Changes(before?.Held));
        return state == before ? before : state;
    }

    void RestoreMacros(MacroState state, bool renewed)
    {
        (macrosOwn, ownMacros) = (state.Own, state.Own ? state.Project : null);
        if (!state.Own)
        {
            if (renewed)
                (macrosRead, fileMacros) = (false, null);
            if (state.Project != null)
                (macrosRead, fileMacros) = (true, state.Project);
        }
        (state.Own ? ownMacros : fileMacros)?.Restore(state.Held);
    }
}
