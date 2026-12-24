using System.Xml.Linq;
using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>XmlMaps: the schemas whose elements are bound to cells of a workbook. Measured: questions/vba/vbaexcel3/15-joined, "Maps".</summary>
sealed class XmlMapsObject(Workbook book) : BookPart(book)
{
    /// <summary>What a program gets for XML that is none, and for a map that cannot be written as XML (measured).</summary>
    const int NoXml = -2147467259, NotExportable = -2147217406;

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
        var bytes = excel.FileOf(text) ?? throw ExcelErrors.Failed();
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

    /// <summary>Fills what is bound to a map; its number is that of <see cref="XmlImportResult"/>.</summary>
    public static async ValueTask<VbaValue> ImportAsync(ExcelApplication excel, XmlMap map, string xml, bool? overwrite, string type)
    {
        excel.Settle(map.Bindings.FirstOrDefault()?.Sheet.Workbook ?? excel.ActiveWorkbook ?? throw ExcelErrors.Failed());
        var result = XmlImportResult.Success;
        Try(() => result = map.Import(xml, overwrite), "Import", type);
        foreach (var sheet in map.Bindings.GroupBy(b => b.Sheet))
            await excel.Changed(sheet.Key, [.. sheet.Select(b => b.Range)]);
        return (int)result;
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
        t.Get("RootElementNamespace As XmlNamespace", o => new XmlNamespaceObject(o, o.Map.RootNamespace, ""));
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
            var result = await XmlMapsObject.ImportAsync(o.Excel, o.Map, XmlMapsObject.TextOf(o.Excel, a[0].ToText()), a.Has(1) ? a[1].ToBoolean() : null, "XmlMap");
            XmlMapsObject.From(o.Map, a[0].ToText());
            return result;
        });
        t.Method("ImportXml(XmlData As String, [Overwrite]) As XlXmlImportResult", async (o, a) => await XmlMapsObject.ImportAsync(o.Excel, o.Map, a[0].ToText(), a.Has(1) ? a[1].ToBoolean() : null, "XmlMap"));
        // Workbooks are not written as XML by a map here: every map tells that it cannot be, as Excel's do whose cells do not make a document.
        t.Get("IsExportable As Boolean", o => o.Map == null);
        t.Method("Export(Url As String, [Overwrite]) As XlXmlExportResult", (_, _) => throw XmlMapsObject.CannotWrite());
        t.Method("ExportXml(ByRef Data As String) As XlXmlExportResult", (_, _) => throw XmlMapsObject.CannotWrite());
        t.Method("Delete", o => o.Map.Delete());
        t.Inherits(Shared);
    });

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
        t.Get("Namespace As XmlNamespace", o => new XmlNamespaceObject(o, (string?)XElement.Parse(o.Text).Attribute("targetNamespace") ?? "", ""));
        t.Inherits(Shared);
    });

    int Place => place;

    string Text => map.Map.Schemas is var all && place < all.Count ? all[place] : throw ExcelErrors.Deleted();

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
            ? await XmlMapsObject.ImportAsync(o.Excel, o.Owner.Map, XmlMapsObject.TextOf(o.Excel, address), null, "XmlDataBinding") : throw ExcelErrors.Invalid());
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
        t.Method("SetValue(Map As XmlMap, XPath As String, [SelectionNamespace], [Repeating])", (o, a) =>
        {
            var map = (a.Object<XmlMapObject>(0) ?? throw ExcelErrors.Mismatch()).Map;
            XmlMapsObject.Try(() => o.Sheet.BindXml(o.Place, map, a[1].ToText(), a.Flag(3, false), a.Text(2)), "SetValue", "XPath");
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
