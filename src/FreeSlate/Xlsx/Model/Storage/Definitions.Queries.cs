using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Model.Storage;

// Tables a query of the workbook fills. The engine behind Excel asks for their rows itself: an object of the database says how it reaches the
// query, a view lists what each gives, and the definitions of a table are bound to that. For a table of the workbook there is none of this,
// Excel hands its rows over.
static partial class Definitions
{
    /// <summary>What the view is called that lists the tables of all queries.</summary>
    public const string View = "Sandbox";

    static readonly XNamespace Xs = Schema, SetOf = "urn:schemas-microsoft-com:xml-msdata", Extra = "urn:schemas-microsoft-com:xml-msprop";

    /// <summary>The most characters a text may have that a query gives.</summary>
    const int LongestText = 32_766;

    /// <summary>That values are those of a column a query gives.</summary>
    static XElement From(string table, string column) => Typed("Source", "ColumnBinding", New("TableID", table), New("ColumnID", XmlConvert.EncodeLocalName(column)));

    /// <summary>What values are that a query gives; the texts they are shown as are of the same source ("NameColumn").</summary>
    static XElement Bound(string name, string type, string blanks, (string Table, string Column) from)
    {
        var shown = name == "NameColumn" && type != "Binary" ? "WChar" : type;
        var values = Values(name, shown, type switch { "WChar" => LongestText, "Binary" => LongestBytes, _ => -1 }, blanks);
        var clean = New("InvalidXmlCharacters", "Remove");
        values.Child("NullProcessing")!.AddAfterSelf(clean);
        if (type == "Binary")
            clean.AddAfterSelf(New("MimeType"));
        return values.And(From(from.Table, from.Column));
    }

    /// <summary>That what a definition says comes from the view.</summary>
    public static XElement OfView() => Typed("Source", "DataSourceViewBinding", New("DataSourceViewID", View));

    /// <summary>Notes Power Pivot makes about the editor it shows a query in; Excel makes them too.</summary>
    static XElement EditorNotes() => New("Annotations", Note("IsQueryEditorUsed", "False"), New("Annotation", New("Name", "QueryEditorSerialization")), New("Annotation", New("Name", "TableWidgetSerialization")));

    /// <summary>Binds the definition of a new table to the view.</summary>
    public static XElement OfQuery(this XElement document)
    {
        var dimension = DefinitionText.Object(document, "Dimension");
        dimension.Child("Description")!.AddAfterSelf(EditorNotes());
        dimension.Child("EstimatedSize")!.AddAfterSelf(OfView());
        return document;
    }

    /// <summary>Makes the definition of where a new table's rows come from ask a query.</summary>
    /// <param name="source">The number of the object that says how the query is reached.</param>
    /// <param name="query">What is asked, a statement.</param>
    public static XElement Asking(this XElement document, string source, string query)
    {
        var partition = DefinitionText.Object(document, "Partition");
        partition.Child("Description")!.AddAfterSelf(EditorNotes());
        partition.Child("ProcessingPriority")!.AddAfterSelf(Errors());
        partition.Child("AggregationDesignID")!.AddAfterSelf(Typed("Source", "QueryBinding", New("DataSourceID", source), New("QueryDefinition", query)));
        return document;
    }

    /// <summary>How the engine reaches a query of the workbook.</summary>
    /// <param name="name">The name of the workbook's connection.</param>
    public static XElement DataSource(string database, string id, string name, string connection, DateTime now)
    {
        var source = Object("DataSource", name, id, 0, now);
        source.SetAttributeValue(Instance + "type", "RelationalDataSource");
        return Document(source.And(New("Annotations", Note("ConnectionEditUISource", "SqlServer"))).With("PermissionFileList").And(New("ConnectionString", connection)).With("Timeout=P0D")
            .And(New("ImpersonationInfo").With("ImpersonationMode=ImpersonateCurrentUser Account")).With("MaxActiveConnections=10 Isolation=ReadCommitted"), database);
    }

    /// <summary>The view without tables: the schema of a DataSet of .NET.</summary>
    /// <param name="locale">The name of the model's language ("de-DE").</param>
    public static XElement DataSourceView(string database, string locale, string source, DateTime now) =>
        Document(Object("DataSourceView", View, View, 0, now).And(
            New("Schema",
                new XElement(Xs + "schema", new XAttribute("id", "NewDataSet"), new XAttribute(XNamespace.Xmlns + "xs", Schema), new XAttribute(XNamespace.Xmlns + "msdata", SetOf.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + "msprop", Extra.NamespaceName),
                    new XElement(Xs + "element", new XAttribute("name", "NewDataSet"), new XAttribute(SetOf + "IsDataSet", "true"), new XAttribute(SetOf + "Locale", locale),
                        new XElement(Xs + "complexType", new XElement(Xs + "choice", new XAttribute("minOccurs", "0"), new XAttribute("maxOccurs", "unbounded"))))),
                new XElement("NewDataSet")),
            New("DataSourceID", source)), database);

    /// <summary>The list of a view's tables; null for a view that is none of Excel's.</summary>
    public static XElement? Tables(XElement view) => view.Child("Schema")?.Element(Xs + "schema")?.Element(Xs + "element")?.Element(Xs + "complexType")?.Element(Xs + "choice");

    /// <summary>The columns of a table of a view.</summary>
    public static XElement? Columns(XElement table) => table.Element(Xs + "complexType")?.Element(Xs + "sequence");

    /// <summary>A table in a view.</summary>
    /// <param name="source">The number of the object that says how its query is reached; null for that of the view itself.</param>
    /// <param name="query">What is asked: a statement.</param>
    /// <param name="table">The name of a table of the source, where nothing is asked but that; null for a statement of somebody.</param>
    /// <param name="kind">"Table" for one of a database, "View" for all else.</param>
    public static XElement ViewTable(string id, string name, string? source, string query, string? table, string kind) =>
        new(Xs + "element", new XAttribute("name", XmlConvert.EncodeLocalName(id)), new XAttribute(SetOf + "Locale", ""), source == null ? null : new XAttribute(Extra + "DataSourceID", source),
            new XAttribute(Extra + "IsLogical", "True"), new XAttribute(Extra + "QueryDefinition", table == null ? query : $"     {query} "), new XAttribute(Extra + "FriendlyName", name), new XAttribute(Extra + "TableType", kind),
            new XAttribute(Extra + "DbTableName", table ?? name), new XAttribute(Extra + "Description", name), new XElement(Xs + "complexType", new XElement(Xs + "sequence")));

    /// <summary>A column of a table in a view.</summary>
    /// <param name="type">The engine's name of the type of its values.</param>
    public static XElement ViewColumn(string id, string name, string type)
    {
        var column = new XElement(Xs + "element", new XAttribute("name", XmlConvert.EncodeLocalName(name)), new XAttribute(Extra + "FriendlyName", id), new XAttribute(Extra + "DbColumnName", name));
        if (type != "WChar")
            column.Add(new XAttribute("type", "xs:" + type switch { "BigInt" => "long", "Double" => "double", "Currency" => "decimal", "Date" => "dateTime", "Boolean" => "boolean", _ => "base64Binary" }));
        column.Add(new XAttribute("minOccurs", "0"));
        if (type == "WChar")
            column.Add(new XElement(Xs + "simpleType", new XElement(Xs + "restriction", new XAttribute("base", "xs:string"), new XElement(Xs + "maxLength", new XAttribute("value", LongestText)))));
        return column;
    }

    /// <summary>Has a table of a view say what is asked now.</summary>
    public static void Ask(XElement table, string query)
    {
        if (table.Attribute(Extra + "QueryDefinition") is { } said && said.Value.Trim() != query)
            said.Value = query;
    }

    /// <summary>What a view calls a table or a column.</summary>
    public static string ViewName(XElement element) => XmlConvert.DecodeName((string?)element.Attribute("name") ?? "") ?? "";
}
