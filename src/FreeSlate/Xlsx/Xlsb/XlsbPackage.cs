using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// Turns the package of a binary workbook into the package of the .xlsx file Excel writes for it: every part of records
/// becomes the XML part Excel writes in its place (workbook.bin becomes workbook.xml and so on), the relationships and
/// content types follow, the binary indexes go; drawings, charts, the theme, the properties, pictures, printer settings
/// and the macros stay as they are, as they are the same in both.
/// </summary>
static class XlsbPackage
{
    const string Ml = "application/vnd.openxmlformats-officedocument.spreadsheetml.";

    /// <summary>The content type of the main part of a binary workbook.</summary>
    public const string MainType = "application/vnd.ms-excel.sheet.binary.macroEnabled.main";

    /// <summary>What the content types of binary parts begin with; what follows names the kind of part.</summary>
    const string Binaries = "application/vnd.ms-excel.";

    /// <summary>The kinds of binary parts, with the content type of the XML part each becomes.</summary>
    static readonly Dictionary<string, string> Types = new(StringComparer.OrdinalIgnoreCase)
    {
        ["sheet.binary.macroEnabled.main"] = Ml + "sheet.main+xml",
        ["worksheet"] = Ml + "worksheet+xml",
        ["macrosheet"] = Binaries + "macrosheet+xml",
        ["intlmacrosheet"] = Binaries + "intlmacrosheet+xml",
        ["dialogsheet"] = Ml + "dialogsheet+xml",
        ["chartsheet"] = Ml + "chartsheet+xml",
        ["styles"] = Ml + "styles+xml",
        ["sharedStrings"] = Ml + "sharedStrings+xml",
        ["comments"] = Ml + "comments+xml",
        ["table"] = Ml + "table+xml",
        ["tableSingleCells"] = Ml + "tableSingleCells+xml",
        ["calcChain"] = Ml + "calcChain+xml",
        ["externalLink"] = Ml + "externalLink+xml",
        ["sheetMetadata"] = Ml + "sheetMetadata+xml",
        ["volatileDependencies"] = Ml + "volatileDependencies+xml",
        ["connections"] = Ml + "connections+xml",
        ["queryTable"] = Ml + "queryTable+xml",
        ["PivotTable"] = Ml + "pivotTable+xml",
        ["pivotCacheDefinition"] = Ml + "pivotCacheDefinition+xml",
        ["pivotCacheRecords"] = Ml + "pivotCacheRecords+xml",
        ["slicer"] = Binaries + "slicer+xml",
        ["slicerCache"] = Binaries + "slicerCache+xml",
        ["revisionHeaders"] = Ml + "revisionHeaders+xml",
        ["revisionLog"] = Ml + "revisionLog+xml",
        ["userNames"] = Ml + "userNames+xml",
    };

    /// <summary>Binary parts that have no part in an .xlsx file: the indexes of the sheets' records.</summary>
    static readonly HashSet<string> Indexes = new(StringComparer.OrdinalIgnoreCase)
    {
        Binaries + "binIndexWs",
        Binaries + "binIndexMs",
    };

    const string BinaryIndex = "http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex";

    /// <summary>Whether the bytes are those of a package whose main part is a binary workbook.</summary>
    public static bool Is(OpcPackage package) =>
        package.FirstRelationship("/", "officeDocument") is { External: false } main && package.Exists(main.Target)
        && string.Equals(package.ContentType(main.Target), MainType, StringComparison.OrdinalIgnoreCase);

    /// <summary>The package as an .xlsx package.</summary>
    /// <exception cref="InvalidDataException">The file is no binary workbook, or its records are damaged.</exception>
    public static OpcPackage Open(byte[] bytes, Diagnostics diagnostics)
    {
        if (bytes is [0xD0, 0xCF, ..])
            throw new InvalidDataException("The file is a compound file, no binary workbook package.");
        var package = OpcPackage.Open(bytes);
        try
        {
            Convert(package, diagnostics);
        }
        catch (Exception e) when (e is ArgumentException or IndexOutOfRangeException or OverflowException or KeyNotFoundException
                                      or System.Xml.XmlException or FormatException)
        {
            package.Dispose();
            throw new InvalidDataException("The binary workbook is damaged: " + e.Message, e);
        }
        catch
        {
            package.Dispose();
            throw;
        }
        return package;
    }

    /// <summary>
    /// What the formulas of a binary workbook name: its sheets, links and names, the other workbooks' sheets and names
    /// and the tables; and which sheet each sheet's part is.
    /// </summary>
    internal static Book Gather(OpcPackage package, string workbook, out Dictionary<string, int> sheetParts)
    {
        var book = new Book();
        WorkbookPart.Gather(package.ReadBytes(workbook), book);
        foreach (var link in book.Links)
        {
            if (link.Kind == LinkKind.External && link.RelId != null && package.Relationship(workbook, link.RelId) is { External: false } r
                && package.Exists(r.Target) && Binary(package, r.Target))
                ExternalLinkPart.Gather(package.ReadBytes(r.Target), link);
        }
        sheetParts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < book.SheetRelationships.Count; i++)
        {
            if (book.SheetRelationships[i] is { } id && package.Relationship(workbook, id) is { External: false } r && package.Exists(r.Target))
                sheetParts.TryAdd(r.Target, i);
        }
        foreach (var sheet in sheetParts.Keys)
        {
            foreach (var r in package.Relationships(sheet))
            {
                if (r.Is("table") && !r.External && package.Exists(r.Target) && Binary(package, r.Target))
                    TablePart.Gather(package.ReadBytes(r.Target), book);
            }
        }
        return book;
    }

    static void Convert(OpcPackage package, Diagnostics diagnostics)
    {
        var workbook = package.FirstRelationship("/", "officeDocument") is { External: false } main ? main.Target
            : throw new InvalidDataException("The file is no workbook: its package names no main part.");
        if (!package.Exists(workbook))
            throw new InvalidDataException($"The file is no workbook: its main part {workbook} is missing.");
        if (!string.Equals(package.ContentType(workbook), MainType, StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("The file is no binary workbook: its main part is " + package.ContentType(workbook) + ".");

        var book = Gather(package, workbook, out var sheetParts);

        // The styles first: the runs of rich text name their fonts.
        var types = package.PartNames.Where(p => !p.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) && p != OpcPackage.ContentTypesPart)
            .ToDictionary(p => p, package.ContentType, StringComparer.OrdinalIgnoreCase);
        IReadOnlyList<string> runFonts = [];
        var converted = new Dictionary<string, (string Name, byte[] Bytes, string Type)>(StringComparer.OrdinalIgnoreCase);
        if (package.FirstRelationship(workbook, "styles") is { External: false } styles && types.TryGetValue(styles.Target, out var stylesType)
            && stylesType.Equals(Binaries + "styles", StringComparison.OrdinalIgnoreCase))
        {
            converted[styles.Target] = (XmlName(styles.Target), StylesPart.ToXml(package.ReadBytes(styles.Target), diagnostics, out var fonts), Types["styles"]);
            runFonts = fonts;
        }

        var dropped = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var hasMacros = package.FirstRelationship(workbook, "vbaProject") is { External: false } vba && package.Exists(vba.Target);
        foreach (var (name, type) in types)
        {
            if (converted.ContainsKey(name))
                continue;
            if (Indexes.Contains(type))
            {
                dropped.Add(name);
                continue;
            }
            if (!type.StartsWith(Binaries, StringComparison.OrdinalIgnoreCase) || type.EndsWith("+xml", StringComparison.OrdinalIgnoreCase))
                continue;
            if (!Types.TryGetValue(type[Binaries.Length..], out var xmlType))
            {
                // What the engine makes nothing of goes, with the relationships to it.
                diagnostics.Note("package", "left out " + type);
                dropped.Add(name);
                continue;
            }
            var kind = type[Binaries.Length..].ToLowerInvariant();
            if (hasMacros && string.Equals(name, workbook, StringComparison.OrdinalIgnoreCase))
                xmlType = Binaries + "sheet.macroEnabled.main+xml";
            converted[name] = (XmlName(name), Part(name, kind), xmlType);
        }

        // The parts: the new ones in, the old ones out.
        foreach (var (name, (newName, bytes, _)) in converted)
        {
            package.Remove(name);
            package.Replace(newName, bytes);
        }
        foreach (var name in dropped)
        {
            package.Remove(name);
            var rels = OpcPackage.RelationshipsPart(name);
            if (package.Exists(rels))
                package.Remove(rels);
        }

        // The relationships, which follow the parts they come from and point to.
        var renamed = converted.ToDictionary(c => c.Key, c => c.Value.Name, StringComparer.OrdinalIgnoreCase);
        foreach (var rels in package.PartNames.Where(p => p.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            var source = OpcPackage.SourcePart(rels);
            var target = renamed.TryGetValue(source, out var newSource) ? OpcPackage.RelationshipsPart(newSource) : rels;
            var bytes = Relationships(package.ReadBytes(rels), source, renamed, dropped);
            if (!string.Equals(target, rels, StringComparison.OrdinalIgnoreCase))
                package.Remove(rels);
            package.Replace(target, bytes);
        }

        // The content types of the parts as they are now.
        var now = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (name, type) in types)
        {
            if (dropped.Contains(name))
                continue;
            if (converted.TryGetValue(name, out var c))
                now[c.Name] = c.Type;
            else
                now[name] = type;
        }
        package.Replace(OpcPackage.ContentTypesPart, ContentTypes(package.ReadBytes(OpcPackage.ContentTypesPart), now));
        Openable.Complete(package, converted[workbook].Name);

        // The markup of a part.
        byte[] Part(string name, string kind)
        {
            var bytes = package.ReadBytes(name);
            // The sheet formulas stand on: the part itself, or the one it belongs to.
            var sheet = sheetParts.TryGetValue(name, out var own) ? own
                : kind is "table" && sheetParts.Keys.FirstOrDefault(s => package.Relationships(s).Any(r => string.Equals(r.Target, name, StringComparison.OrdinalIgnoreCase))) is { } owner ? sheetParts[owner] : -1;
            (book.Sheet, book.MacroSheet) = (sheet, kind is "macrosheet" or "intlmacrosheet");
            var context = new ExchangeContext { Diagnostics = diagnostics, Book = book, RunFonts = runFonts, Part = kind, Date1904 = book.Date1904, SheetIndex = sheet };
            return kind switch
            {
                "sheet.binary.macroenabled.main" => WorkbookShapes.Part.ReadPart(bytes, context),
                "worksheet" => SheetPart.ToXml(bytes, SheetPart.Worksheet, context),
                "macrosheet" or "intlmacrosheet" => SheetPart.ToXml(bytes, SheetPart.MacroSheet, context),
                "dialogsheet" => SheetPart.ToXml(bytes, SheetPart.DialogSheet, context),
                "chartsheet" => SheetPart.ToXml(bytes, ChartSheetShapes.Part, context),
                "sharedstrings" => StringsPart.ToXml(bytes, runFonts, diagnostics),
                "comments" => CommentsPart.Root.ReadPart(bytes, context),
                "table" => TableShapes.Table.ReadPart(bytes, context),
                "tablesinglecells" => TableShapes.SingleCells.ReadPart(bytes, context),
                "calcchain" => CalcChainPart.ToXml(bytes),
                "externallink" => ExternalLinkPart.Root.ReadPart(bytes, context),
                "sheetmetadata" => MetadataShapes.Metadata.ReadPart(bytes, context),
                "volatiledependencies" => MetadataShapes.Volatile.ReadPart(bytes, context),
                "connections" => ConnectionShapes.Connections.ReadPart(bytes, context),
                "querytable" => QueryTableShapes.Definition.ReadPart(bytes, context),
                "pivottable" => PivotShapes.Definition.ReadPart(bytes, context),
                "pivotcachedefinition" => PivotCacheShapes.Definition.ReadPart(bytes, context),
                "pivotcacherecords" => PivotRecords.Read(bytes, Definition(name), diagnostics),
                "slicer" => SlicerShapes.Slicers.ReadPart(bytes, context),
                "slicercache" => SlicerShapes.Cache.ReadPart(bytes, context),
                "revisionheaders" or "revisionlog" or "usernames" => RevisionShapes.Read(kind, bytes, context),
                _ => StylesPart.ToXml(bytes, diagnostics, out _),
            };
        }

        // The definition of the cache whose rows a part holds.
        byte[]? Definition(string rows) =>
            types.Keys.FirstOrDefault(p => types[p].Equals(Binaries + "pivotCacheDefinition", StringComparison.OrdinalIgnoreCase)
                && package.Relationships(p).Any(r => string.Equals(r.Target, rows, StringComparison.OrdinalIgnoreCase))) is { } found ? package.ReadBytes(found) : null;
    }

    static bool Binary(OpcPackage package, string part) =>
        package.ContentType(part).StartsWith(Binaries, StringComparison.OrdinalIgnoreCase)
        && !package.ContentType(part).EndsWith("+xml", StringComparison.OrdinalIgnoreCase);

    /// <summary>The name an .xlsx file gives the part: .bin becomes .xml.</summary>
    static string XmlName(string part) =>
        part.EndsWith(".bin", StringComparison.OrdinalIgnoreCase) ? part[..^4] + ".xml" : part + ".xml";

    const string RelationshipsNs = "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>A relationships part with its targets renamed as the parts are, without the binary index and the parts that went.</summary>
    internal static byte[] Relationships(byte[] bytes, string source, Dictionary<string, string> renamed, HashSet<string> dropped)
    {
        XDocument document;
        using (var stream = new MemoryStream(bytes, writable: false))
            document = XDocument.Load(stream);
        var directory = source == "/" ? "/" : source[..(source.LastIndexOf('/') + 1)];
        foreach (var relationship in document.Root!.Elements(XName.Get("Relationship", RelationshipsNs)).ToList())
        {
            if ((string?)relationship.Attribute("Type") is { } type)
            {
                if (type == BinaryIndex)
                {
                    relationship.Remove();
                    continue;
                }
                if (Transitional(type) is { } other)
                    relationship.SetAttributeValue("Type", other);
            }
            if (string.Equals((string?)relationship.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase))
                continue;
            var target = (string?)relationship.Attribute("Target") ?? "";
            var resolved = Resolve(directory, target);
            if (dropped.Contains(resolved))
            {
                relationship.Remove();
                continue;
            }
            if (!renamed.TryGetValue(resolved, out var name))
                continue;
            // The name is written as before where only its extension is another.
            var (was, now) = (Path.GetExtension(resolved), Path.GetExtension(name));
            relationship.SetAttributeValue("Target",
                target.EndsWith(was, StringComparison.OrdinalIgnoreCase) && string.Equals(resolved[..^was.Length] + now, name, StringComparison.OrdinalIgnoreCase) ? target[..^was.Length] + now
                : Uri.EscapeDataString(name).Replace("%2F", "/"));
        }
        return Written(document);
    }

    /// <summary>The type of a relationship of Strict's as the transitional format names it, which is the only one a binary workbook is of; null for any other.</summary>
    static string? Transitional(string type)
    {
        const string strict = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
        if (!type.StartsWith(strict, StringComparison.Ordinal))
            return null;
        return "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + type[strict.Length..] switch
        {
            "extendedProperties" => "extended-properties",
            "customProperties" => "custom-properties",
            var kind => kind,
        };
    }

    static byte[] Written(XDocument document)
    {
        document.Declaration = new XDeclaration("1.0", "UTF-8", "yes");
        using var output = new MemoryStream();
        using (var writer = System.Xml.XmlWriter.Create(output, new System.Xml.XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false }))
            document.Save(writer);
        return output.ToArray();
    }

    /// <summary>A target resolved against the folder of the part it comes from, as the package resolves it.</summary>
    static string Resolve(string directory, string target)
    {
        target = Uri.UnescapeDataString(target.Replace('\\', '/'));
        var segments = new List<string>((target.StartsWith('/') ? "" : directory).Split('/', StringSplitOptions.RemoveEmptyEntries));
        foreach (var segment in target.Split('/', StringSplitOptions.RemoveEmptyEntries))
        {
            if (segment == "..")
            {
                if (segments.Count > 0)
                    segments.RemoveAt(segments.Count - 1);
            }
            else if (segment != ".")
                segments.Add(segment);
        }
        return "/" + string.Join('/', segments);
    }

    const string ContentTypesNs = "http://schemas.openxmlformats.org/package/2006/content-types";

    /// <summary>
    /// The content types part for the parts as they are: the defaults the package had (but the binary workbook's), and an
    /// override for every part its extension does not tell. In a binary workbook the extension .bin stands for the
    /// workbook's own part, as Excel writes it.
    /// </summary>
    internal static byte[] ContentTypes(byte[] original, Dictionary<string, string> parts, bool binary = false)
    {
        XDocument document;
        using (var stream = new MemoryStream(original, writable: false))
            document = XDocument.Load(stream);
        XNamespace ns = ContentTypesNs;
        var defaults = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["rels"] = "application/vnd.openxmlformats-package.relationships+xml",
            ["xml"] = "application/xml",
        };
        if (binary)
            defaults["bin"] = MainType;
        foreach (var d in document.Root!.Elements(ns + "Default"))
        {
            var extension = (string?)d.Attribute("Extension") ?? "";
            var type = (string?)d.Attribute("ContentType") ?? "";
            if (extension.Length == 0 || defaults.ContainsKey(extension) || type.Equals(MainType, StringComparison.OrdinalIgnoreCase))
                continue;
            defaults[extension] = type;
        }
        var root = new XElement(ns + "Types");
        foreach (var (extension, type) in defaults)
            root.Add(new XElement(ns + "Default", new XAttribute("Extension", extension), new XAttribute("ContentType", type)));
        foreach (var (name, type) in parts.OrderBy(p => p.Key, StringComparer.Ordinal))
        {
            var extension = Path.GetExtension(name).TrimStart('.');
            if (defaults.TryGetValue(extension, out var byExtension) && string.Equals(byExtension, type, StringComparison.OrdinalIgnoreCase))
                continue;
            root.Add(new XElement(ns + "Override", new XAttribute("PartName", name), new XAttribute("ContentType", type)));
        }
        return Written(new XDocument(root));
    }
}
