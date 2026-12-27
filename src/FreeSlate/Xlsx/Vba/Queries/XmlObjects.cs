using System.Xml.Linq;
using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>XmlMaps: the schemas whose elements are bound to cells of a workbook. Measured: questions/vba/vbaexcel3/15-joined, "Maps".</summary>
sealed class XmlMapsObject(Workbook book) : BookPart(book)
{
    /// <summary>What a program gets for XML that is none, and for a map that cannot be written as XML (measured).</summary>
    public const int NoXml = -2147467259;
    const int NotExportable = -2147217406;

    /// <summary>What it gets for a file that is not there, and for a cell with a character XML has no place for (measured).</summary>
    const int NotRead = -2147217376;

    public static readonly VbaType Described = VbaType.Of<XmlMapsObject>("XmlMaps", t =>
    {
        t.Collection("XmlMap", o => o.Book.XmlMaps.Count, (o, index) =>
        {
            var all = o.Book.XmlMaps;
            return ArgumentReading.Place(index, all.Count, i => all[i].Name) is >= 0 and var at ? new XmlMapObject(o.Book, all[at]) : throw ExcelErrors.OutOfRange();
        });
        // The text of a schema or of a document, or where it lies.
        t.Method("Add(Schema As String, [RootElementName]) As XmlMap", (o, a) =>
        {
            var text = o.TextOf(a[0].ToText());
            var known = o.Book.XmlMaps.Count;
            Try(() => o.Book.XmlMaps.Add(text, a.Text(1)), "Add", "XmlMaps");
            var made = o.Book.XmlMaps[known];
            // Excel says "Map" in its language where the engine keeps to English.
            if (o.Book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) && made.Name.EndsWith("_Map", StringComparison.Ordinal) && o.Book.XmlMaps[made.Name[..^4] + "_Zuordnung"] == null)
                made.Name = made.Name[..^4] + "_Zuordnung";
            return new XmlMapObject(o.Book, made);
        });
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    /// <summary>A map that got the document of a file is refreshed from there (measured); one that was given the XML itself stays with what it had.</summary>
    public static void From(XmlMap map, string address)
    {
        if (!IsXml(address))
            map.Source = address;
    }

    static bool IsXml(string text) => text.AsSpan().TrimStart('\uFEFF').TrimStart().StartsWith("<", StringComparison.Ordinal);

    /// <summary>XML itself, or that of a file the host has for macros.</summary>
    public string TextOf(string text) => TextOf(Excel, text);

    public static string TextOf(ExcelApplication excel, string text)
    {
        if (IsXml(text))
            return text;
        var bytes = excel.FileOf(text) ?? throw new VbaException(NotRead, "The XML file could not be opened.");
        using var stream = new MemoryStream(bytes);
        try
        {
            // The document says itself what letters it is written in.
            using var reader = System.Xml.XmlReader.Create(stream, new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Prohibit, XmlResolver = null });
            return XDocument.Load(reader).ToString(SaveOptions.DisableFormatting);
        }
        catch (System.Xml.XmlException)
        {
            throw new VbaException(NoXml, "Cannot load XML.");
        }
    }

    public static void Try(Action change, string method, string type)
    {
        try
        {
            change();
        }
        catch (FormatException)
        {
            throw new VbaException(NoXml, "Cannot load XML.");
        }
        catch (Exception e) when (e is ArgumentException or InvalidOperationException)
        {
            throw ExcelErrors.MethodFailed(method, type);
        }
    }

    /// <summary>
    /// Fills what is bound to a map, between the two events of it: a procedure that refuses it makes it an error (measured). Then each cell and each table with
    /// rows says that it was changed.
    /// </summary>
    /// <param name="address">Where the document is; what is no address for one given as a text.</param>
    /// <param name="refreshes">Whether the map is filled again from where it was filled before.</param>
    /// <param name="isNew">Whether the map was made for the document: to refuse that is no error, and the map stays.</param>
    /// <returns>The number of <see cref="XmlImportResult"/>.</returns>
    public static async ValueTask<VbaValue> ImportAsync(XmlMapObject on, string xml, bool? overwrite, string type, string address = "<", bool refreshes = false, bool isNew = false)
    {
        var (excel, book) = (on.Excel, on.Book);
        // What is no XML is none before anybody is asked.
        Try(() => XmlData.XmlText.Read(xml), "Import", type);
        if (await excel.RefusedAsync(book, "BeforeXmlImport", "WorkbookBeforeXmlImport", on, Told(book, address), refreshes))
            return isNew ? (int)XmlImportResult.Success : throw ExcelErrors.Failed();
        excel.Settle(book);
        var result = XmlImportResult.Success;
        Try(() => result = on.Map.Import(xml, overwrite), "Import", type);
        var tables = new HashSet<Table>();
        foreach (var bound in on.Map.Bindings.ToList())
        {
            if (bound.Table is not { } table)
                await excel.Changed(bound.Sheet, [bound.Range]);
            else if (tables.Add(table) && !table.IsEmpty)
                await excel.Changed(bound.Sheet, [table.DataRange]);
        }
        await excel.RaiseAsync(book, "AfterXmlImport", "WorkbookAfterXmlImport", on, refreshes, (int)result);
        return (int)result;
    }

    /// <summary>The header of a table that was made for a map is told twice (measured).</summary>
    public static async ValueTask HeadedAsync(ExcelApplication excel, Worksheet sheet, RangeRef header)
    {
        await excel.Changed(sheet, [header]);
        await excel.Changed(sheet, [header]);
    }

    /// <summary>The address events tell: that of the document, or the word for none.</summary>
    static string Told(Workbook book, string address) => IsXml(address) ? book.Culture.Language.NoAddress : address;

    /// <summary>
    /// The text of the document of a map, between the two events of it (measured: a map that cannot be written, a procedure that refuses it, tables without
    /// a row and a character that XML has no place for each are an error of their own). Its number is 0 where it fits the schema and 1 where it does not.
    /// </summary>
    public static async ValueTask<(int Result, string Text)> ExportAsync(XmlMapObject on)
    {
        var (text, result) = await WrittenAsync(on, "<", m => (m.Export(out var fits), fits), null);
        return (result, text);
    }

    /// <summary>Writes the document into a file of the host.</summary>
    /// <param name="given">The path as the macro gave it.</param>
    /// <param name="path">The same with its folder; none is written where it is empty.</param>
    /// <param name="noFolder">The error where the folder is not there.</param>
    public static async ValueTask<int> ExportAsync(XmlMapObject on, string given, string path, VbaException noFolder)
    {
        var (_, result) = await WrittenAsync(on, given, m => (m.ExportFile(out var fits), fits), bytes =>
        {
            if (path.Length == 0)
                return;
            if (!on.Excel.HasFolderOf(path))
                throw noFolder;
            on.Excel.WriteNew(path, bytes);
        });
        return result;
    }

    static async ValueTask<(T Document, int Result)> WrittenAsync<T>(XmlMapObject on, string address, Func<XmlMap, (T, bool)> write, Action<T>? put)
    {
        on.Excel.Settle(on.Book);
        if (!on.Map.IsExportable)
            throw CannotWrite();
        var told = Told(on.Book, address);
        if (await on.Excel.RefusedAsync(on.Book, "BeforeXmlExport", "WorkbookBeforeXmlExport", on, told))
            throw ExcelErrors.Failed();
        T document;
        int result;
        try
        {
            on.Excel.Settle(on.Book);
            (document, var fits) = write(on.Map);
            result = fits ? 0 : 1;
        }
        catch (InvalidOperationException e)
        {
            throw ExcelErrors.Failed(e.Message);
        }
        catch (FormatException e)
        {
            throw new VbaException(NotRead, e.Message);
        }
        put?.Invoke(document);
        await on.Excel.RaiseAsync(on.Book, "AfterXmlExport", "WorkbookAfterXmlExport", on, told, result);
        return (document, result);
    }

    public static VbaException CannotWrite() => new(NotExportable, "Cannot save or export XML data. The XML maps in this workbook are not exportable.");
}

/// <summary>XmlMap: a schema and how documents of it are taken in.</summary>
sealed class XmlMapObject(Workbook book, XmlMap map) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<XmlMapObject>("XmlMap", t =>
    {
        t.Get("_Default As String", o => o.Map.Name);
        t.Default("_Default");
        t.Property("Name As String", o => o.Map.Name, (o, value) => XmlMapsObject.Try(() => o.Map.Name = value.ToText(), "Name", "XmlMap"));
        t.Get("RootElementName As String", o => o.Map.RootElement);
        t.Get("RootElementNamespace As XmlNamespace", o => XmlNamespaceObject.Of(o, o.Map.RootNamespace));
        t.Get("Schemas As XmlSchemas", o => new XmlSchemasObject(o));
        t.Get("DataBinding As XmlDataBinding", o => new XmlDataBindingObject(o));
        t.Get("WorkbookConnection As WorkbookConnection", o => o.Map.Connection is { } connection ? new ConnectionObject(connection) : VbaValue.Nothing);
        foreach (var (name, read, write) in new (string, Func<XmlMap, bool>, Action<XmlMap, bool>)[]
        {
            ("ShowImportExportValidationErrors", m => m.ShowValidationErrors, (m, on) => m.ShowValidationErrors = on), ("AdjustColumnWidth", m => m.AdjustColumnWidth, (m, on) => m.AdjustColumnWidth = on),
            ("PreserveColumnFilter", m => m.PreserveColumnFilter, (m, on) => m.PreserveColumnFilter = on), ("PreserveNumberFormatting", m => m.PreserveNumberFormatting, (m, on) => m.PreserveNumberFormatting = on),
            ("AppendOnImport", m => m.AppendOnImport, (m, on) => m.AppendOnImport = on),
        })
            t.Property(name + " As Boolean", o => read(o.Map), (o, value) => write(o.Map, value.ToBoolean()));
        t.Kept("SaveDataSourceDefinition As Boolean", false, o => o.Excel.KeptOf(o.Identity));
        t.Method("Import(Url As String, [Overwrite]) As XlXmlImportResult", async (o, a) =>
        {
            var result = await XmlMapsObject.ImportAsync(o, XmlMapsObject.TextOf(o.Excel, a[0].ToText()), a.Has(1) ? a[1].ToBoolean() : null, "XmlMap", a[0].ToText());
            XmlMapsObject.From(o.Map, a[0].ToText());
            return result;
        });
        t.Method("ImportXml(XmlData As String, [Overwrite]) As XlXmlImportResult", async (o, a) => await XmlMapsObject.ImportAsync(o, a[0].ToText(), a.Has(1) ? a[1].ToBoolean() : null, "XmlMap"));
        t.Get("IsExportable As Boolean", o =>
        {
            o.Excel.Settle(o.Book);
            return o.Map.IsExportable;
        });
        t.Method("Export(Url As String, [Overwrite]) As XlXmlExportResult", async (o, a) =>
        {
            var given = a[0].ToText();
            var path = given.Length == 0 ? "" : ExcelApplication.PathOf(a, given);
            if (!o.Map.IsExportable)
                throw XmlMapsObject.CannotWrite();
            if (path.Length > 0 && !a.Flag(1, false) && o.Excel.HasFile(path))
                throw new VbaException(XmlMapsObject.NoXml, "Method 'Export' of object 'XmlMap' failed");
            return await XmlMapsObject.ExportAsync(o, given, path, new VbaException(NoFolder, "The file could not be accessed."));
        });
        t.Method("ExportXml(ByRef Data As String) As XlXmlExportResult", async (o, a) =>
        {
            a.Set(0, "");
            var (result, text) = await XmlMapsObject.ExportAsync(o);
            a.Set(0, text);
            return result;
        });
        t.Method("Delete", o => o.Map.Delete());
        t.Inherits(Shared);
    });

    /// <summary>What Export raises where the folder of the file is not there (measured).</summary>
    const int NoFolder = -2147287037;

    /// <exception cref="VbaException">Error 424: the map was deleted.</exception>
    public XmlMap Map => Book.XmlMaps.Contains(map) ? map : throw ExcelErrors.Deleted();

    public override VbaType Type => Described;

    public override object Identity => (Book, nameof(XmlMapObject), map.GetHashCode());
}

/// <summary>XmlSchemas: the schemas of a map, that of the root element first.</summary>
sealed class XmlSchemasObject(XmlMapObject map) : BookPart(map.Book)
{
    public static readonly VbaType Described = VbaType.Of<XmlSchemasObject>("XmlSchemas", t =>
    {
        t.Collection("XmlSchema", o => o.Owner.Map.Schemas.Count, (o, index) =>
            ArgumentReading.Place(index, o.Owner.Map.Schemas.Count, i => XmlSchemaObject.Called(i)) is >= 0 and var at ? new XmlSchemaObject(o.Owner, at) : throw ExcelErrors.OutOfRange());
        t.Inherits(Shared);
    });

    XmlMapObject Owner => map;

    public override VbaType Type => Described;

    public override VbaObject? Parent => map;
}

sealed class XmlSchemaObject(XmlMapObject map, int place) : BookPart(map.Book)
{
    public static readonly VbaType Described = VbaType.Of<XmlSchemaObject>("XmlSchema", t =>
    {
        t.Get("Name As String", o => Called(o.Place));
        t.Get("XML As String", o => o.Text);
        t.Get("Namespace As XmlNamespace", o => XmlNamespaceObject.Of(o, (string?)o.Schema.Attribute("targetNamespace") ?? ""));
        t.Inherits(Shared);
    });

    int Place => place;

    XElement Schema => map.Map.Schemas is var all && place < all.Count ? XElement.Parse(all[place]) : throw ExcelErrors.Deleted();

    /// <summary>The schema on one line, without the word that its names without a prefix are of no namespace: that the file needs, and not the schema.</summary>
    string Text
    {
        get
        {
            var schema = Schema;
            if ((string?)schema.Attribute("xmlns") == "")
                schema.Attribute("xmlns")!.Remove();
            return schema.ToString(SaveOptions.DisableFormatting).Replace(" />", "/>", StringComparison.Ordinal);
        }
    }

    public static string Called(int place) => "Schema" + (place + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);

    public override VbaType Type => Described;

    public override VbaObject? Parent => map;
}

/// <summary>XmlNamespace: an address and the prefix paths use for it.</summary>
sealed class XmlNamespaceObject(BookPart owner, string uri, string prefix) : BookPart(owner.Book)
{
    public static readonly VbaType Described = VbaType.Of<XmlNamespaceObject>("XmlNamespace", t =>
    {
        t.Get("_Default As String", o => o.Address);
        t.Default("_Default");
        t.Get("Uri As String", o => o.Address);
        t.Get("Prefix As String", o => o.Short);
        t.Inherits(Shared);
    });

    /// <summary>The namespace with the prefix the paths of the workbook have for it.</summary>
    public static XmlNamespaceObject Of(BookPart owner, string uri) => new(owner, uri, XmlData.MapPart.Declared(owner.Book.XmlMaps.Namespaces).FirstOrDefault(p => p.Value == uri).Key ?? "");

    string Address => uri;

    string Short => prefix;

    public override VbaType Type => Described;

    public override VbaObject? Parent => owner;
}

/// <summary>XmlNamespaces: the addresses the paths of a workbook's bindings use.</summary>
sealed class XmlNamespacesObject(Workbook book) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<XmlNamespacesObject>("XmlNamespaces", t =>
    {
        t.Collection("XmlNamespace", o => o.All.Count, (o, index) =>
        {
            var all = o.All;
            return ArgumentReading.Place(index, all.Count, i => all[i].Prefix) is >= 0 and var at ? new XmlNamespaceObject(o, all[at].Uri, all[at].Prefix) : throw ExcelErrors.OutOfRange();
        });
        t.Get("Value As String", o => o.Book.XmlMaps.Namespaces);
        t.Refused("InstallManifest", "expansion packs are not installed here");
        t.Inherits(Shared);
    });

    /// <summary>The declarations "xmlns:ns1='urn:shop'" one by one.</summary>
    List<(string Prefix, string Uri)> All
    {
        get
        {
            var text = Book.XmlMaps.Namespaces;
            return text.Length == 0 ? [] : [.. XElement.Parse($"<a {text}/>").Attributes().Where(a => a.IsNamespaceDeclaration).Select(a => (a.Name.LocalName, a.Value))];
        }
    }

    public override VbaType Type => Described;
}

/// <summary>XmlDataBinding: the document a map is filled from again.</summary>
sealed class XmlDataBindingObject(XmlMapObject map) : BookPart(map.Book)
{
    public static readonly VbaType Described = VbaType.Of<XmlDataBindingObject>("XmlDataBinding", t =>
    {
        t.Get("_Default As String", o => o.Address);
        t.Default("_Default");
        t.Get("SourceUrl As String", o => o.Address);
        t.Method("Refresh As XlXmlImportResult", async (o, _) => o.Address is { Length: > 0 } address
            ? await XmlMapsObject.ImportAsync(o.Owner, XmlMapsObject.TextOf(o.Excel, address), null, "XmlDataBinding", address, true) : throw ExcelErrors.Invalid());
        t.Method("LoadSettings(Url As String)", (o, a) => { o.Owner.Map.Source = a[0].ToText(); });
        t.Method("ClearSettings", o => o.Owner.Map.Source = null);
        t.Inherits(Shared);
    });

    XmlMapObject Owner => map;

    string Address => map.Map.Source ?? "";

    public override VbaType Type => Described;

    public override VbaObject? Parent => map;
}

/// <summary>XPath: the element of a schema that a cell or a column of a table takes.</summary>
sealed class XPathObject(Worksheet sheet, CellRef cell, VbaObject owner) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<XPathObject>("XPath", t =>
    {
        t.Get("_Default As String", o => o.Bound?.XPath ?? "");
        t.Default("_Default");
        t.Get("Value As String", o => o.Bound?.XPath ?? "");
        t.Get("Map As XmlMap", o => o.Bound is { } bound ? new XmlMapObject(o.Book, bound.Map) : throw ExcelErrors.CannotGet("Map", "XPath"));
        t.Get("Repeating As Boolean", o => o.Bound?.Table != null);
        t.Method("SetValue(Map As XmlMap, XPath As String, [SelectionNamespace], [Repeating])", async (o, a) =>
        {
            var map = (a.Object<XmlMapObject>(0) ?? throw ExcelErrors.Mismatch()).Map;
            var known = o.Sheet.Tables.Count();
            if (!map.HasPath(a[1].ToText(), a.Text(2)))
                throw new VbaException(XmlMapsObject.NoXml, XmlData.XmlBindings.NoPath);
            XmlMapsObject.Try(() => o.Sheet.BindXml(o.Place, map, a[1].ToText(), a.Flag(3, false), a.Text(2)), "SetValue", "XPath");
            if (o.Sheet.Tables.Count() > known)
                await XmlMapsObject.HeadedAsync(o.Excel, o.Sheet, RangeRef.Parse(o.Place));
            return default;
        });
        t.Method("Clear", o =>
        {
            if (o.Bound != null)
                XmlMapsObject.Try(() => o.Sheet.UnbindXml(o.Place), "Clear", "XPath");
        });
        t.Inherits(Shared);
    });

    string Place => cell.ToString();

    XmlBinding? Bound => Sheet.XmlBinding(Place);

    public override VbaType Type => Described;

    public override VbaObject? Parent => owner;

    /// <summary>The cells bound to a path: of a column all, or its data alone. A map tells which of several.</summary>
    public static VbaValue Find(Worksheet sheet, VbaArguments a, bool dataOnly)
    {
        var (path, map) = (a[0].ToText(), a.Object<XmlMapObject>(2)?.Map);
        foreach (var bound in sheet.Workbook.XmlMaps.Where(m => map == null || m.Equals(map)).SelectMany(m => m.Bindings))
        {
            if (bound.Sheet != sheet || !string.Equals(bound.XPath, path, StringComparison.Ordinal))
                continue;
            if (bound.Table is not { } table)
                return new RangeObject(sheet, bound.Range);
            if (dataOnly)
                return table.IsEmpty ? VbaValue.Nothing : new RangeObject(sheet, bound.Range);
            return new RangeObject(sheet, bound.Range with { Row = table.Range.Row, LastRow = table.Range.LastRow - table.TotalsRows });
        }
        return VbaValue.Nothing;
    }
}
