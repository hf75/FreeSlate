using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.IO;
using FreeSlate.Xlsx.Metadata;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate;

/// <summary>
/// An Excel workbook opened to read it, to change it and to save it: its sheets with their cells, values and formulas.
/// Saved, it is the file it was read from in every byte the changes do not reach: parts nobody changed are copied, a
/// changed sheet is written anew from its cells with everything else its part said kept as it was, and what the engine
/// does not act on (macros, queries, the data model, connections, controls) stays in the file untouched. Only its digital
/// signatures go from a file that was changed, as in Excel (see IsSigned).
/// </summary>
public sealed partial class Workbook : IDisposable
{
    readonly List<Worksheet> sheets = [];
    readonly string part;
    readonly XDocument markup;
    SharedStrings? strings;
    WorkbookMetadata? metadata;

    Workbook(OpcPackage package)
    {
        Package = package;
        part = package.FirstRelationship("/", "officeDocument")?.Target
               ?? throw new InvalidDataException("The file is no workbook: its package names no main part.");
        if (!package.Exists(part))
            throw new InvalidDataException($"The file is no workbook: its main part {part} is missing.");
        using (var stream = new MemoryStream(package.ReadBytes(part), false))
            markup = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
        var root = markup.Root!;
        var main = root.Name.Namespace;
        if (root.Name.LocalName != "workbook")
            throw new InvalidDataException($"The file is no workbook: its main part is a {root.Name.LocalName}.");
        date1904 = Flag(root.Element(main + "workbookPr")?.Attribute("date1904"));
        displayed = CalculationSetting("fullPrecision") is "0" or "false";
        // The version of Excel's ways the workbook was made for, in an extension of its own.
        foreach (var extension in root.Element(main + "extLst")?.Elements(main + "ext") ?? [])
        {
            if (string.Equals((string?)extension.Attribute("uri"), CompatibilityExtension, StringComparison.OrdinalIgnoreCase)
                && extension.Elements().FirstOrDefault(e => e.Name.LocalName == "version") is { } version
                && int.TryParse((string?)version.Attribute("setVersion"), out var set) && set > 0)
                CompatibilityVersion = set;
        }
        foreach (var sheet in root.Element(main + "sheets")?.Elements(main + "sheet") ?? [])
        {
            var id = sheet.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Value;
            var relationship = id == null ? null : package.Relationship(part, id);
            var kind = relationship?.Type is { } type
                ? type.EndsWith("/chartsheet", StringComparison.Ordinal) ? SheetKind.Chart
                : type.EndsWith("/dialogsheet", StringComparison.Ordinal) ? SheetKind.Dialog
                : type.EndsWith("Macrosheet", StringComparison.Ordinal) ? SheetKind.Macro
                : SheetKind.Worksheet
                : SheetKind.Worksheet;
            var visibility = (string?)sheet.Attribute("state") switch
            {
                "hidden" => SheetVisibility.Hidden,
                "veryHidden" => SheetVisibility.VeryHidden,
                _ => SheetVisibility.Visible,
            };
            var target = relationship is { External: false } && package.Exists(relationship.Target) ? relationship.Target : null;
            sheets.Add(new Worksheet(this, (string?)sheet.Attribute("name") ?? "", kind, visibility, target));
        }
        // The sheet in front cannot be a hidden one: Excel shows it.
        var front = root.Element(main + "bookViews")?.Element(main + "workbookView")?.Attribute("activeTab")?.Value is { } tab
                    && int.TryParse(tab, out var index) ? index : 0;
        if ((uint)front < (uint)sheets.Count && sheets[front].Visibility != SheetVisibility.Visible)
            sheets[front].Shown(SheetVisibility.Visible);
    }

    /// <summary>
    /// Opens a workbook file of any kind (see <see cref="WorkbookFormat"/>), a password-protected one with its password.
    /// The file is read into memory and stays free.
    /// </summary>
    /// <exception cref="PasswordException">The file needs a password, or the password is wrong.</exception>
    /// <exception cref="InvalidDataException">The file is no workbook, or it is damaged.</exception>
    public static Workbook Open(string path, string? password = null) => Open(File.ReadAllBytes(path), password, SheetNameOfFile(path));

    internal OpcPackage Package { get; }

    /// <summary>The drawings and charts read so far, to be changed piece by piece.</summary>
    internal PartCache Parts => pieces ??= new PartCache(Package);

    PartCache? pieces;

    /// <summary>
    /// The version of Excel's ways of calculating the workbook was made for. Excel changes how some functions work
    /// only for workbooks that say they want it, so that old workbooks calculate as they always did: from version 2
    /// on, the text functions (LEN, LEFT, MID, FIND, REPLACE and the like) count a character beyond the basic plane,
    /// an emoji, as the one character it is; before, as the two units it is written with. Workbooks without the
    /// setting are of version 1; new workbooks are made with the newest the engine knows.
    /// </summary>
    public int CompatibilityVersion { get; } = 1;

    /// <summary>The extension of the workbook part that holds <see cref="CompatibilityVersion"/>.</summary>
    internal const string CompatibilityExtension = "{D14903EA-33C4-47F7-8F05-3474C54BE107}";

    /// <summary>Whether texts count a character written with two units as one.</summary>
    internal bool CountsPairs => CompatibilityVersion >= 2;

    /// <summary>The sheets in the order of their tabs.</summary>
    public IReadOnlyList<Worksheet> Sheets => sheets;

    /// <summary>The sheet of a name (letters in either case), null where the workbook has none.</summary>
    public Worksheet? Sheet(string name) => sheets.Find(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));

    internal int IndexOf(Worksheet sheet) => sheets.IndexOf(sheet);

    /// <summary>Whether cells got or lost formulas: the file's list of the order formulas are calculated in no longer holds.</summary>
    internal bool FormulasChanged;

    /// <summary>The part of the texts the cells share, named by the workbook's relationships; null where it has none.</summary>
    string? StringsPart => Package.FirstRelationship(part, "sharedStrings") is { External: false } relationship && Package.Exists(relationship.Target) ? relationship.Target : null;

    internal SharedStrings Strings => strings ??= SharedStrings.Read(StringsPart is { } name ? Package.ReadBytes(name) : null);

    /// <summary>What the workbook says about cells and values beside the cells: which formulas are dynamic arrays, which errors the newer ones are.</summary>
    internal WorkbookMetadata Metadata => metadata ??= WorkbookMetadata.Read(Package, part);

    /// <summary>Marks every sheet as changed, so that saving writes each from what it holds: what a check of reading and writing asks for.</summary>
    internal void TouchAll()
    {
        var revision = Revision;
        foreach (var sheet in sheets.Where(s => s.HasCells && s.Part != null))
            sheet.Touch();
        // Nothing holds another value: no formula waits for that.
        Revision = revision;
    }

    /// <summary>Writes the workbook's file, in Office Open XML and of the kind the workbook is of, to a stream.</summary>
    public void Save(Stream output) => Package.Save(output, PackageSignatures.Settled(Package, WithHistory(SavedParts())));

    /// <summary>The parts that differ from those of the package the workbook was opened from, those that go as null.</summary>
    /// <param name="macros">Whether the file is to hold the macros, where there are any.</param>
    /// <param name="cells">Whether the parts of sheets, their texts and what the workbook says of cells are among them; a writer of another format takes those from the sheets.</param>
    internal Dictionary<string, byte[]?> SavedParts(bool macros = true, bool cells = true)
    {
        Settle();
        var parts = new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase);
        SettleModel();
        // A writer of another format takes the formulas from the sheets: the links keep their numbers for it.
        var unused = SaveLinks(parts, renumber: cells);
        if (cells)
            SaveCells(parts);
        else
        {
            // Dialog sheets have no cells: they are markup to a writer of another format as well.
            foreach (var sheet in sheets.Where(s => s is { Changed: true, HasGrid: true, HasCells: false, Part: not null }))
                parts[sheet.Part!] = SheetWriter.Write(sheet, Strings);
        }
        var calculated = Calculated();
        if (WriteNames() | WriteSheets() | partChanged | calculated.Count > 0 | unused.Count > 0)
            parts[part] = WorkbookPart(unused, calculated);
        savedNumbers = null;
        SaveStyles(parts);
        // Shapes show what their cells do; other programs show what the file says of them.
        if (Revision > 0)
        {
            foreach (var (drawing, renewed) in Xlsx.Objects.LinkedTexts.Stale(this))
                parts[drawing] = PackageParts.Bytes(Xlsx.Shapes.ChartCanvas.Leave(renewed));
            foreach (var (image, renewed) in Xlsx.Objects.LinkedPictures.Stale(this))
                parts[image] = renewed;
        }
        // The calculation chain lists cells with formulas; where those changed, Excel builds it anew from a file without one.
        if (FormulasChanged && Package.FirstRelationship(part, "calcChain") is { External: false } chain)
            PackageParts.Remove(Package, parts, part, chain);
        SaveTopics(parts);
        WorkbookPython.Save(python, this, parts);
        Xlsx.Charts.ChartCaches.Save(this, namesChanged, parts);
        SaveMacros(parts, macros);
        SaveModel(parts);
        // A workbook nobody changed is saved as it came, but for one in another format.
        if (RemovesPersonalInformation && (!cells || parts.Count > 0 || Package.Changes is { Replaced.Count: > 0 } or { Removed.Count: > 0 }))
            LeaveOutPeople(parts);
        return parts;
    }

    /// <summary>The name of the workbook's own part.</summary>
    internal string Part => part;

    void SaveCells(Dictionary<string, byte[]?> parts)
    {
        metadata?.Begin();
        if (New)
            sheets.ForEach(s => s.Load());
        foreach (var sheet in sheets.Where(s => s.Changed && s.Part != null || SheetWriter.SaysNothingOfColumns(s)))
            parts[sheet.Part!] = SheetWriter.Write(sheet, Strings);
        if (strings is { Changed: true })
        {
            var name = StringsPart;
            if (name == null)
            {
                name = PackageParts.Sibling(part, "sharedStrings.xml");
                PackageParts.Add(Package, parts, part, name, "sharedStrings", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml");
            }
            parts[name] = strings.Write(Package.Exists(name) ? Package.ReadBytes(name) : null, markup.Root!.Name.NamespaceName);
        }
        metadata?.Write(Package, parts, part, markup.Root!.Name.NamespaceName);
    }

    static bool Flag(XAttribute? attribute) => attribute?.Value is "1" or "true" or "on";

    public void Dispose() => Package.Dispose();
}
