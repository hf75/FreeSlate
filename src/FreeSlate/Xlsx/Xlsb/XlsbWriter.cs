using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// Writes a workbook as a binary one (.xlsb, [MS-XLSB]): the package it is saved as, with the parts Excel keeps as
/// records turned into these (what <see cref="XlsbPackage"/> does the other way). Sheets and texts come from what the
/// workbook holds, the other parts from their markup by the shapes that describe both; drawings, charts, the theme,
/// the properties, pictures and macros are the same in both kinds of files. What the format has no record for is left
/// out, as Excel leaves it out.
/// </summary>
sealed class XlsbWriter
{
    /// <summary>The parts a binary workbook has as records, by the last segment of the type of the relationships that name them, with their content types there.</summary>
    static readonly Dictionary<string, string> Kinds = new(StringComparer.OrdinalIgnoreCase)
    {
        ["officeDocument"] = XlsbPackage.MainType,
        ["worksheet"] = Type("worksheet"), ["chartsheet"] = Type("chartsheet"), ["dialogsheet"] = Type("dialogsheet"),
        ["xlMacrosheet"] = Type("macrosheet"), ["xlIntlMacrosheet"] = Type("intlmacrosheet"),
        ["styles"] = Type("styles"), ["sharedStrings"] = Type("sharedStrings"), ["calcChain"] = Type("calcChain"), ["comments"] = Type("comments"),
        ["table"] = Type("table"), ["tableSingleCells"] = Type("tableSingleCells"), ["externalLink"] = Type("externalLink"), ["sheetMetadata"] = Type("sheetMetadata"),
        ["queryTable"] = Type("queryTable"), ["connections"] = Type("connections"), ["volatileDependencies"] = Type("volatileDependencies"),
        ["pivotTable"] = Type("PivotTable"), ["pivotCacheDefinition"] = Type("pivotCacheDefinition"), ["pivotCacheRecords"] = Type("pivotCacheRecords"),
        ["slicer"] = Type("slicer"), ["slicerCache"] = Type("slicerCache"),
        ["revisionHeaders"] = Type("revisionHeaders"), ["revisionLog"] = Type("revisionLog"), ["usernames"] = Type("userNames"), ["wsSortMap"] = Type("wsSortMap"),
    };

    static string Type(string kind) => "application/vnd.ms-excel." + kind;

    readonly Workbook book;
    readonly StyleRecords styles;

    /// <summary>The parts that differ from those of the package the workbook was opened from.</summary>
    readonly Dictionary<string, byte[]?> parts;

    /// <summary>What the formulas of all parts refer to, and what is known of colors.</summary>
    public ExchangeContext Context { get; }

    /// <summary>The texts of cells.</summary>
    public TextRecords Texts { get; }

    XlsbWriter(Workbook book, Diagnostics diagnostics)
    {
        this.book = book;
        parts = book.SavedParts(cells: false);
        var tables = new FormulaTables(book, TokenFormat.Xlsb);
        Context = new ExchangeContext { Diagnostics = diagnostics, Workbook = book, Tables = tables, Tokens = new TokenWriter(TokenFormat.Xlsb, tables), Styles = book.Styles, Date1904 = book.Date1904 };
        styles = new StyleRecords(book.Package.FirstRelationship(book.Part, "styles") is { External: false } related ? Root(related.Target) : null, Context);
        Context.Texts = Texts = new TextRecords(styles, book.Styles);
    }

    /// <summary>The bytes of the file.</summary>
    public static byte[] Write(Workbook book) => Write(book, new Diagnostics());

    /// <summary>The bytes of the file, with notes of what could not be written.</summary>
    internal static byte[] Write(Workbook book, Diagnostics diagnostics) => new XlsbWriter(book, diagnostics).Write();

    static XElement? Parsed(byte[] bytes)
    {
        try
        {
            using var stream = new MemoryStream(bytes, false);
            using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
            var document = XDocument.Load(reader, LoadOptions.PreserveWhitespace);
            return Strict.Transition(document).Root;
        }
        catch (XmlException)
        {
            return null;
        }
    }

    /// <summary>The root of a part as it is saved; null for one the workbook does not have, or that is no markup.</summary>
    XElement? Root(string part)
    {
        var bytes = parts.TryGetValue(part, out var changed) ? changed : book.Package.Exists(part) ? book.Package.ReadBytes(part) : null;
        return bytes == null ? null : Parsed(bytes);
    }

    static byte[] Records(Shape shape, XElement root, ExchangeContext context)
    {
        var records = new RecordWriter();
        shape.Write(records, root, context);
        return records.ToArray();
    }

    // ----------------------------------------------------------------------------------------------------------------

    byte[] Write()
    {
        var sheets = Sheets();
        using var saved = new MemoryStream();
        book.Package.Save(saved, PackageSignatures.Settled(book.Package, parts));
        using var package = OpcPackage.Open(saved.ToArray());
        Convert(package, sheets);
        using var output = new MemoryStream();
        package.Save(output);
        return output.ToArray();
    }

    /// <summary>The sheets' parts, written first: the tables of texts, formulas and metadata are what they ask for. In the package that is saved they are empty.</summary>
    Dictionary<string, byte[]> Sheets()
    {
        var sheets = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        var empty = "<none/>"u8.ToArray();
        book.Metadata.Begin();
        foreach (var sheet in book.Sheets)
        {
            if (sheet.Part is not { } part || sheets.ContainsKey(part))
                continue;
            Context.Part = sheet.Name;
            Context.SheetId = Number(sheet);
            Context.Tables!.Stand(sheet);
            if (sheet.HasCells)
                sheets[part] = SheetRecords.Write(this, sheet);
            else if (Root(part) is { } root)
                sheets[part] = SheetRecords.Write(this, sheet, root);
            else
                continue;
            parts[part] = empty;
        }
        book.Metadata.Write(book.Package, parts, book.Part, "http://schemas.openxmlformats.org/spreadsheetml/2006/main");
        if (book.Package.FirstRelationship(book.Part, "sharedStrings") is { External: false } texts && book.Package.Exists(texts.Target))
            parts[texts.Target] = empty;
        else if (Texts.Any)
            Add("sharedStrings.xml", "sharedStrings", empty);
        if (book.Package.FirstRelationship(book.Part, "styles") is not { External: false } looks || !book.Package.Exists(looks.Target))
            Add("styles.xml", "styles", empty);
        return sheets;
    }

    /// <summary>Adds a part the workbook does not have yet.</summary>
    void Add(string file, string kind, byte[] content)
    {
        var name = PackageParts.Sibling(book.Part, file);
        PackageParts.Add(book.Package, parts, book.Part, name, kind, "application/xml");
        parts[name] = content;
    }

    readonly Dictionary<Worksheet, int> numbers = [];

    /// <summary>The number the workbook's part gives a sheet, which stays with it wherever it stands.</summary>
    int Number(Worksheet sheet)
    {
        if (numbers.Count == 0 && Root(book.Part) is { } root)
        {
            var listed = root.Elements().FirstOrDefault(e => e.Name.LocalName == "sheets")?.Elements().ToList() ?? [];
            for (var i = 0; i < book.Sheets.Count && i < listed.Count; i++)
                numbers[book.Sheets[i]] = int.TryParse((string?)listed[i].Attribute("sheetId"), out var id) ? id : i + 1;
        }
        return numbers.GetValueOrDefault(sheet);
    }

    /// <summary>Turns the package that was saved into one of records.</summary>
    void Convert(OpcPackage package, Dictionary<string, byte[]> sheets)
    {
        var names = package.PartNames.Where(p => !p.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) && p != OpcPackage.ContentTypesPart).ToList();
        // Entries of the archive that are no parts (folders, what another program threw away) stay behind: Excel refuses a
        // workbook whose list of types names them (measured with decimal-format.xlsx of Apache POI).
        var related = names.Prepend("/").SelectMany(package.Relationships).Where(r => !r.External).Select(r => r.Target).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var name in names.Where(p => !package.HasContentType(p) && !related.Contains(p)))
            package.Remove(name);
        names.RemoveAll(p => !package.Exists(p));
        var types = names.ToDictionary(p => p, package.ContentType, StringComparer.OrdinalIgnoreCase);

        // What a part is, its relationship says, and which sheet it belongs to; content types are wrong in files of some programs.
        var kinds = new Dictionary<string, (string Kind, string Source)>(StringComparer.OrdinalIgnoreCase);
        foreach (var source in names.Prepend("/"))
        {
            foreach (var relationship in package.Relationships(source))
            {
                var kind = relationship.Type[(relationship.Type.LastIndexOf('/') + 1)..];
                if (!relationship.External && Kinds.ContainsKey(kind) && package.Exists(relationship.Target))
                    kinds.TryAdd(relationship.Target, (kind, source));
            }
        }
        var workbook = package.FirstRelationship("/", "officeDocument")!.Target;
        var converted = new Dictionary<string, byte[]>(sheets, StringComparer.OrdinalIgnoreCase);
        // What markup says of the controls of forms, the old drawing says too.
        var dropped = new HashSet<string>(names.SelectMany(package.Relationships).Where(r => !r.External && r.Is("ctrlProp")).Select(r => r.Target), StringComparer.OrdinalIgnoreCase);
        var owners = book.Sheets.Where(s => s.Part != null).DistinctBy(s => s.Part, StringComparer.OrdinalIgnoreCase).ToDictionary(s => s.Part!, StringComparer.OrdinalIgnoreCase);
        var links = new List<string>();
        foreach (var (name, (kind, source)) in kinds)
        {
            if (converted.ContainsKey(name) || kind is "officeDocument" or "styles" or "sharedStrings")
                continue;
            if (kind.Equals("externalLink", StringComparison.OrdinalIgnoreCase))
            {
                links.Add(name);
                continue;
            }
            Context.Part = name;
            Context.Tables!.Stand(owners.GetValueOrDefault(source));
            // The logs of a shared workbook hang on the list of its saves, which says what was looked at of them.
            if (kind.Equals("revisionLog", StringComparison.OrdinalIgnoreCase))
                Context.Reviewed = RevisionShapes.Reviewed(Parsed(package.ReadBytes(source)));
            if (kind.Equals("pivotCacheRecords", StringComparison.OrdinalIgnoreCase) && PivotRecords.Write(package.ReadBytes(name), Parsed(package.ReadBytes(source))) is { } rows)
                converted[name] = rows;
            else if (Parsed(package.ReadBytes(name)) is { } root && Part(kind, root) is { } bytes)
                converted[name] = bytes;
            else
            {
                Context.Diagnostics.Note("package", "left out " + name);
                dropped.Add(name);
            }
        }
        // The names, whose formulas may name others; then what refers to nothing any more.
        var defined = WorkbookRecords.Names(Context);
        Context.Tables!.Stand(null);
        var main = Parsed(package.ReadBytes(workbook)) ?? throw new InvalidDataException("The workbook has no part of its own.");
        foreach (var name in links)
        {
            Context.Part = name;
            if (Parsed(package.ReadBytes(name)) is { } root)
                converted[name] = SmallRecords.ExternalLink(root, Link(package, workbook, main, name), Context);
            else
                dropped.Add(name);
        }
        Context.Part = "workbook";
        converted[workbook] = WorkbookRecords.Write(main, defined, Context);
        foreach (var (name, (kind, _)) in kinds)
        {
            if (kind == "styles")
                converted[name] = styles.Write();
            else if (kind == "sharedStrings" && Texts.Any)
                converted[name] = Texts.Write();
            else if (kind == "sharedStrings")
                dropped.Add(name);
        }

        // The parts by their names now, their relationships and types with them.
        var renamed = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var taken = new HashSet<string>(names, StringComparer.OrdinalIgnoreCase);
        foreach (var (name, bytes) in converted)
        {
            var stem = name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) ? name[..^4] : name;
            var renaming = stem + ".bin";
            for (var number = 1; !taken.Add(renaming); number++)
                renaming = $"{stem}_{number}.bin";
            renamed.Add(name, renaming);
            package.Remove(name);
            package.Replace(renaming, bytes);
        }
        foreach (var name in dropped)
        {
            package.Remove(name);
            if (package.Exists(OpcPackage.RelationshipsPart(name)))
                package.Remove(OpcPackage.RelationshipsPart(name));
        }
        foreach (var rels in package.PartNames.Where(p => p.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            var source = OpcPackage.SourcePart(rels);
            var bytes = XlsbPackage.Relationships(package.ReadBytes(rels), source, renamed, dropped);
            var target = renamed.TryGetValue(source, out var now) ? OpcPackage.RelationshipsPart(now) : rels;
            if (!string.Equals(target, rels, StringComparison.OrdinalIgnoreCase))
                package.Remove(rels);
            package.Replace(target, bytes);
        }
        var current = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (name, type) in types)
        {
            if (renamed.TryGetValue(name, out var now))
                current[now] = Kinds[kinds[name].Kind];
            else if (!dropped.Contains(name))
            {
                current[name] = type;
                Transition(package, name, type);
            }
        }
        package.Replace(OpcPackage.ContentTypesPart, XlsbPackage.ContentTypes(package.ReadBytes(OpcPackage.ContentTypesPart), current, binary: true));
    }

    /// <summary>A part that stays markup, in the namespaces of the transitional format: a binary workbook has no others.</summary>
    static void Transition(OpcPackage package, string name, string type)
    {
        if (!type.EndsWith("xml", StringComparison.OrdinalIgnoreCase))
            return;
        var bytes = package.ReadBytes(name);
        if (!Strict.IsStrict(Encoding.UTF8.GetString(bytes, 0, Math.Min(bytes.Length, 65536))))
            return;
        try
        {
            var document = package.ReadXml(name);
            // Excel knows the old drawings (Requires="v"): it takes what stands for them in a strict file, mostly nothing since
            // the old drawing holds the shape, and refuses a binary workbook with the alternative (measured with
            // universal-content-strict.xlsx of ClosedXML).
            XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            foreach (var alternative in document.Descendants(mc + "AlternateContent").ToList())
            {
                if (alternative.Parent != null && alternative.Elements(mc + "Choice").FirstOrDefault(c => (string?)c.Attribute("Requires") == "v") is { } old)
                    alternative.ReplaceWith(old.Nodes());
            }
            package.Replace(name, PackageParts.Bytes(document));
        }
        catch (XmlException)
        {
            // What is no markup stays what it is.
        }
    }

    /// <summary>What formulas know of the other workbook a part is about.</summary>
    FormulaTables.Link? Link(OpcPackage package, string workbook, XElement main, string part)
    {
        var number = 0;
        foreach (var reference in main.Elements().FirstOrDefault(e => e.Name.LocalName == "externalReferences")?.Elements() ?? [])
        {
            if (reference.Name.LocalName != "externalReference")
                continue;
            number++;
            if (Exchange.Attribute(reference, "r:id") is { } id && package.Relationship(workbook, id) is { External: false } relationship
                && string.Equals(relationship.Target, part, StringComparison.OrdinalIgnoreCase))
                return Context.Tables!.Links.Find(l => l.Kind == FormulaTables.LinkKind.Other && l.Number == number);
        }
        return null;
    }

    /// <summary>The records of a part; null for a kind that is not written.</summary>
    byte[]? Part(string kind, XElement root) => kind switch
    {
        "comments" => SmallRecords.Comments(root, Texts, book.Styles.CellFormat(0), Context),
        "calcChain" => SmallRecords.CalculationChain(root),
        "table" => Records(TableShapes.Table, root, Context),
        "tableSingleCells" => Records(TableShapes.SingleCells, root, Context),
        "connections" => Records(ConnectionShapes.Connections, root, Context),
        "pivotCacheDefinition" => Records(PivotCacheShapes.Definition, root, Context),
        "pivotTable" => Records(PivotShapes.Definition, root, Context),
        "queryTable" => Records(QueryTableShapes.Definition, root, Context),
        "slicer" => Records(SlicerShapes.Slicers, root, Context),
        "slicerCache" => Records(SlicerShapes.Cache, root, Context),
        "sheetMetadata" => Records(MetadataShapes.Metadata, root, Context),
        "volatileDependencies" => Records(MetadataShapes.Volatile, root, Context),
        "revisionHeaders" or "revisionLog" or "usernames" => History(kind, root),
        _ => null,
    };

    /// <summary>The records of the history of a shared workbook, whose formulas say in words what they name.</summary>
    byte[]? History(string kind, XElement root)
    {
        Context.Tables!.Identifiers = Number;
        var records = RevisionShapes.Write(kind, root, Context);
        Context.Tables.Identifiers = null;
        return records;
    }
}
