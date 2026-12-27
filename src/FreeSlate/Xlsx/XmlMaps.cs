using System.Collections;
using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Queries;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.XmlData;

namespace FreeSlate.Xlsx;

/// <summary>What came of an import of XML.</summary>
public enum XmlImportResult
{
    /// <summary>All of it fitted the schema.</summary>
    Success,

    /// <summary>The sheet had no room for all rows.</summary>
    ElementsTruncated,

    /// <summary>Something did not fit the schema: another root element, a value of another type. What could be put into cells was.</summary>
    ValidationFailed,
}

/// <summary>A cell, or a column of a table, that takes an element or attribute of an XML document.</summary>
/// <param name="Map">The map it belongs to.</param>
/// <param name="XPath">Where in the document its value stands ("/orders/order/@no"); prefixes are those of <see cref="XmlMaps.Namespaces"/>.</param>
/// <param name="DataType">The type of the values by its name in the schema language ("date", "decimal").</param>
/// <param name="Sheet">The sheet of the cell.</param>
/// <param name="Range">The cell, or the cells of the column's data.</param>
/// <param name="Table">The table the column belongs to; null for a cell by itself.</param>
public sealed record XmlBinding(XmlMap Map, string XPath, string DataType, Worksheet Sheet, RangeRef Range, Table? Table);

/// <summary>
/// The XML maps of a workbook (Developer, XML Source): schemas whose elements and attributes are bound to cells and to
/// columns of tables, which an XML document then fills. In the order they were made; by name whatever its case.
/// </summary>
public sealed class XmlMaps : IReadOnlyList<XmlMap>
{
    readonly Workbook book;
    readonly MapPart part;

    internal XmlMaps(Workbook book) => (this.book, part) = (book, new MapPart(book));

    internal MapPart Part => part;

    List<XmlMap> All => [.. part.Maps.Select(m => new XmlMap(book, part, MapPart.IdOf(m)))];

    public int Count => part.Maps.Count();

    public XmlMap this[int index] => All[index];

    public XmlMap? this[string name] => All.Find(m => string.Equals(m.Name, name, StringComparison.OrdinalIgnoreCase));

    public IEnumerator<XmlMap> GetEnumerator() => All.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    /// <summary>The prefixes the paths of the bindings use, as an XML document declares them ("xmlns:ns1='urn:shop'").</summary>
    public string Namespaces => part.Namespaces;

    /// <summary>
    /// Adds a map from the text of an XML schema, or of an XML document, whose schema is then made of what the document
    /// shows. The map is called by its root element ("orders_Map"). Schemas it refers to by an address are not fetched.
    /// </summary>
    /// <param name="schema">The text of the schema or of the document.</param>
    /// <param name="root">The element documents begin with; it can be left out where the schema has only one such element.</param>
    /// <exception cref="FormatException">The text is no XML, or has a document type (DTD).</exception>
    /// <exception cref="InvalidOperationException">The schema has no such root element, or several and none is named; or the workbook is shared.</exception>
    public XmlMap Add(string schema, string? root = null)
    {
        var element = XmlText.Read(schema);
        var schemas = element.Name == XName.Get("schema", SchemaSet.Xsd) ? [element] : SchemaSet.Of(element);
        return Add(schemas, root ?? (schemas[0] == element ? null : element.Name.LocalName));
    }

    internal XmlMap Add(IReadOnlyList<XElement> schemas, string? root)
    {
        Editing.Refusals.Unshared(book);
        var roots = new SchemaSet(schemas.Take(1)).Roots.ToList();
        if (root == null && roots.Count > 1)
            throw new InvalidOperationException($"The schema has several elements a document can begin with ({string.Join(", ", roots.Take(10).Select(r => r.Name.LocalName))}): one has to be named.");
        var chosen = root == null ? roots.FirstOrDefault() : roots.Find(r => r.Name.LocalName == root);
        if (chosen == null)
            throw new InvalidOperationException(root == null ? "The schema has no element a document can begin with." : $"The schema has no root element {root}.");
        var id = part.Add(schemas, chosen.Name);
        return new XmlMap(book, part, id);
    }
}

/// <summary>A schema whose elements and attributes are bound to cells of the workbook (see <see cref="XmlMaps"/>).</summary>
public sealed class XmlMap : IEquatable<XmlMap>
{
    readonly Workbook book;
    readonly MapPart part;

    internal XmlMap(Workbook book, MapPart part, int id) => (this.book, this.part, Id) = (book, part, id);

    /// <summary>The number bindings name the map by.</summary>
    internal int Id { get; }

    internal XElement Element => part.Find(Id) ?? throw new InvalidOperationException("The XML map is not in the workbook any more.");

    /// <summary>The map's name; another map must not have it.</summary>
    public string Name
    {
        get => (string?)Element.Attribute("Name") ?? "";
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            if (value.Length is 0 or > 65535)
                throw new InvalidOperationException("This is no name for an XML map.");
            if (book.XmlMaps[value] is { } other && other.Id != Id)
                throw new InvalidOperationException("Another XML map has this name.");
            part.Change(Id, m => m.SetAttributeValue("Name", value));
        }
    }

    /// <summary>The element documents of this map begin with.</summary>
    public string RootElement => (string?)Element.Attribute("RootElement") ?? "";

    /// <summary>The namespace of the root element; empty for none.</summary>
    public string RootNamespace => part.Schemas(Element).FirstOrDefault() is { } schema ? (string?)schema.Attribute("targetNamespace") ?? "" : "";

    /// <summary>The texts of the schemas, the one of the root element first.</summary>
    public IReadOnlyList<string> Schemas => [.. part.Schemas(Element).Select(s => s.ToString())];

    /// <summary>Whether an import adds its rows below those that are there, instead of taking their place.</summary>
    public bool AppendOnImport { get => Flag("Append", false); set => Flag("Append", value, false); }

    /// <summary>Whether an import makes the columns as wide as what they hold needs.</summary>
    public bool AdjustColumnWidth { get => Flag("AutoFit", true); set => Flag("AutoFit", value, true); }

    /// <summary>Whether an import leaves the filters and the order of the tables' rows as they are.</summary>
    public bool PreserveColumnFilter { get => Flag("PreserveSortAFLayout", true); set => Flag("PreserveSortAFLayout", value, true); }

    /// <summary>Whether an import leaves the number formats the cells have; else they get those of the schema's types.</summary>
    public bool PreserveNumberFormatting { get => Flag("PreserveFormat", true); set => Flag("PreserveFormat", value, true); }

    /// <summary>Whether Excel tells its user what of a document did not fit the schema.</summary>
    public bool ShowValidationErrors { get => Flag("ShowImportExportValidationErrors", false); set => Flag("ShowImportExportValidationErrors", value, false); }

    bool Flag(string name, bool usual) => (string?)Element.Attribute(name) switch { "true" or "1" => true, "false" or "0" => false, _ => usual };

    void Flag(string name, bool value, bool usual)
    {
        if (Flag(name, usual) != value)
            part.Change(Id, m => m.SetAttributeValue(name, value ? "true" : "false"));
    }

    /// <summary>The cells and table columns bound to the map, sheet by sheet.</summary>
    public IReadOnlyList<XmlBinding> Bindings => [.. book.Sheets.SelectMany(s => XmlBindings.Of(s)).Where(b => b.Map == Id).Select(b => b.Told(book))];

    /// <summary>
    /// Fills the cells and tables bound to the map from an XML document (Developer, Import): a table gets a row for each
    /// element that repeats, with what surrounds it said again in each; what the document lacks is empty then, what the
    /// map does not know is left out. Values are read by the types of the schema (days, times and numbers become such, "007"
    /// of a text stays one), and a value that is none of its type comes as the text it is.
    /// </summary>
    /// <param name="xml">The text of the document.</param>
    /// <param name="overwrite">Whether it takes the place of what is there, or is added below it; by <see cref="AppendOnImport"/> where not given.</param>
    /// <exception cref="FormatException">The text is no XML, or has a document type (DTD).</exception>
    /// <exception cref="InvalidOperationException">No cell is bound to the map, or one of its sheets is protected.</exception>
    public XmlImportResult Import(string xml, bool? overwrite = null)
    {
        _ = Element;
        return Import(XmlText.Read(xml), overwrite);
    }

    internal XmlImportResult Import(XElement document, bool? overwrite) => XmlImporter.Import(book, this, document, overwrite ?? !AppendOnImport);

    /// <summary>Whether a path leads to something of the map's schema a cell can be bound to.</summary>
    internal bool HasPath(string path, string? namespaces) =>
        part.SetOf(Element) is var schemas && part.Steps(path, namespaces) is { } steps && XmlBindings.Find(schemas, this, steps, out _) is { } node && schemas.TypeOf(node) != null;

    /// <summary>
    /// Whether the cells and tables bound to the map make a document (Developer, Export). They do not where nothing is bound, where a list within a list is, a
    /// table has an element that comes only once or elements of several lists, a list is spread over several tables, or an element is one of a choice.
    /// </summary>
    public bool IsExportable => ExportProblem == null;

    /// <summary>Why the map cannot be exported, for the user to read ("Verify Map for Export"); null where it can be.</summary>
    public string? ExportProblem
    {
        get
        {
            _ = Element;
            return XmlExporter.Problem(book, this);
        }
    }

    /// <summary>
    /// What the cells and tables bound to the map hold, as a document of its schema: elements and attributes in the order of the schema, a list with an element
    /// for every row of its table, hidden ones too. Numbers and days are written as the schema's types have them, whatever they look like in the cells; an empty
    /// cell is no element where the schema does not ask for one.
    /// </summary>
    /// <param name="fits">Whether the document fits the schema. It is written either way, as Excel does.</param>
    /// <exception cref="InvalidOperationException">The map cannot be exported (<see cref="ExportProblem"/>), or none of its tables has a row.</exception>
    /// <exception cref="FormatException">A cell has a character that XML does not allow.</exception>
    public string Export(out bool fits)
    {
        _ = Element;
        return XmlExporter.Write(book, this, false, out fits);
    }

    /// <summary>The same as the bytes of a file, in UTF-8.</summary>
    /// <param name="fits">Whether the document fits the schema.</param>
    /// <exception cref="InvalidOperationException">As for the text.</exception>
    public byte[] ExportFile(out bool fits)
    {
        _ = Element;
        return System.Text.Encoding.UTF8.GetBytes(XmlExporter.Write(book, this, true, out fits));
    }

    /// <summary>The connection the map gets its document through; null for a map that was filled from a text.</summary>
    public WorkbookConnection? Connection => SheetSections.Number(Binding(Element), "ConnectionID") is { } id ? book.Connections.Find((int)id) : null;

    /// <summary>
    /// The address of the document the map is filled from, a file's path or a page's; null where there is none. With one given the map is refreshed with
    /// everything else the workbook has from outside (<see cref="Workbook.RefreshAsync"/>): the sources of the workbook's connections are asked for the document.
    /// </summary>
    public string? Source
    {
        get => Connection?.Child("webPr") is { } web ? XString.Decode((string?)web.Attribute("url") ?? "") : null;
        set
        {
            if (Source == value)
                return;
            if (string.IsNullOrEmpty(value))
            {
                Unbind();
                return;
            }
            if (Connection is { Exists: true } known)
            {
                known.Change(element => element.Elements().First(e => e.Name.LocalName == "webPr").SetAttributeValue("url", XString.Encode(value)));
                return;
            }
            // Named after the file, as Excel names it.
            var name = value[(value.LastIndexOfAny(['/', '\\']) + 1)..];
            var made = book.Connections.Add(name.LastIndexOf('.') is > 0 and var end ? name[..end] : name.Length > 0 ? name : "XML", 4, "", (element, main) => element.Add(new XElement(main + "webPr",
                new XAttribute("xml", "1"), new XAttribute("sourceData", "1"), new XAttribute("url", XString.Encode(value)), new XAttribute("htmlTables", "1"), new XAttribute("htmlFormat", "all"))));
            part.Change(Id, map =>
            {
                Binding(map)?.Remove();
                map.AddFirst(new XElement(map.Name.Namespace + "DataBinding", new XAttribute("FileBinding", "true"), new XAttribute("ConnectionID", made.Id), new XAttribute("DataBindingLoadMode", "1")));
            });
        }
    }

    static XElement? Binding(XElement map) => map.Elements().FirstOrDefault(e => e.Name.LocalName == "DataBinding");

    /// <summary>Forgets where the document came from; the connection goes with it.</summary>
    void Unbind()
    {
        var connection = Connection;
        if (Binding(Element) != null)
            part.Change(Id, map => Binding(map)?.Remove());
        if (connection is { Used: false })
            connection.Remove();
    }

    /// <summary>Removes the map; the cells and tables that were bound to it stay with what they hold.</summary>
    public void Delete()
    {
        _ = Element;
        Unbind();
        XmlBindings.Release(book, Id);
        part.Remove(Id);
    }

    public bool Equals(XmlMap? other) => other != null && ReferenceEquals(book, other.book) && Id == other.Id;

    public override bool Equals(object? obj) => Equals(obj as XmlMap);

    public override int GetHashCode() => Id;

    public override string ToString() => string.Create(CultureInfo.InvariantCulture, $"{(string?)part.Find(Id)?.Attribute("Name") ?? "?"} ({Id})");
}
